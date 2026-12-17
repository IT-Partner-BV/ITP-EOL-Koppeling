<#
.SYNOPSIS
  Exact Online-koppeling (GDS -> Exact) - programma voor de gebruiker.
.DESCRIPTION
  Grafische schil rond eol_koppeling.ps1 (dat het echte werk doet, ook in de geplande taak):
  - Verwerken: ACC/MUT-bestanden op de GDS-share oplijsten, inhoud bekijken, aanvinken, proef of echt naar Exact
  - Instellingen: share + gebruiker/wachtwoord, Exact-app (client id/secret/redirect), aanmelden bij Exact,
    dealers -> administraties, btw-code, mail via Outlook
  - Logboek: vorige runs
  Instellingen gaan naar ..\eol_instellingen.psd1 (klant.psd1 blijft onaangeroerd); geheimen enkel DPAPI in %APPDATA%\DmsAgent.
  Starten: snelkoppeling op het bureaublad (Installeer.cmd), of: powershell -ExecutionPolicy Bypass -File eol_gui.ps1
.PARAMETER Schermafdruk
  Enkel voor testen: venster opbouwen, als PNG bewaren en sluiten.
#>
param([string]$Schermafdruk, [string]$Tab)
$ErrorActionPreference = 'Stop'
# Gestart vanuit PowerShell 7? Dan staat diens modulemap in PSModulePath en vindt 5.1 zijn eigen modules niet
# (Import-PowerShellDataFile onbekend). Opkuisen; het kindproces (eol_koppeling.ps1) erft het opgekuiste pad.
if ($PSVersionTable.PSEdition -ne 'Core') {
  $env:PSModulePath = (@($env:PSModulePath -split ';' | Where-Object { $_ -and $_ -notmatch '\\PowerShell\\7|\\Documents\\PowerShell\\Modules|\\Program Files\\PowerShell\\Modules' }) + "$PSHOME\Modules" | Select-Object -Unique) -join ';'
}
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml

$Scripts = $PSScriptRoot
$Root = [IO.Path]::GetFullPath((Join-Path $Scripts '..'))
$Koppeling = Join-Path $Scripts 'eol_koppeling.ps1'
$InstBestand = Join-Path $Root 'eol_instellingen.psd1'
$NL = [Globalization.CultureInfo]::GetCultureInfo('nl-BE')

if (-not ('EolAdmin' -as [type])) {
  Add-Type -TypeDefinition @'
using System.ComponentModel;
public class EolBasis : INotifyPropertyChanged {
  public event PropertyChangedEventHandler PropertyChanged;
  protected void P(string n) { var h = PropertyChanged; if (h != null) h(this, new PropertyChangedEventArgs(n)); }
}
public class EolRij : EolBasis {
  bool kies; public bool Kies { get { return kies; } set { kies = value; P("Kies"); } }
  public bool Kiesbaar { get; set; }
  public string Soort { get; set; } public string SoortKleur { get; set; }
  public string Dealer { get; set; } public string Administratie { get; set; }
  public string Bestand { get; set; } public string Datum { get; set; } public string Aantal { get; set; } public string Kb { get; set; }
  string status; public string Status { get { return status; } set { status = value; P("Status"); } }
  string kleur; public string StatusKleur { get { return kleur; } set { kleur = value; P("StatusKleur"); } }
}
public class EolDealerRij : EolBasis {
  string d, a, n;
  public string Dealer { get { return d; } set { d = value; P("Dealer"); } }
  public string Administratie { get { return a; } set { a = value; P("Administratie"); } }
  public string Naam { get { return n; } set { n = value; P("Naam"); } }
}
public class EolAdmin : EolBasis {
  public string Code { get; set; }
  string t; public string Tekst { get { return t; } set { t = value; P("Tekst"); } }
}
public class EolFout { public string Kop { get; set; } public string Bestand { get; set; } public string Melding { get; set; } public string Uitleg { get; set; } }
'@
}

# ================================================================= instellingen
function Get-Cfg {
  # klant.psd1 is optioneel: een nieuwe klant (pakket van GitHub) vult alles in via Instellingen -> eol_instellingen.psd1
  $kp = Join-Path $Root 'klant.psd1'
  $c = if (Test-Path $kp) { Import-PowerShellDataFile $kp } else { @{ Prefix = 'eol' } }
  if (Test-Path $InstBestand) { $o = Import-PowerShellDataFile $InstBestand; foreach ($k in @($o.Keys)) { $c[$k] = $o[$k] } }
  $c
}
$script:Cfg = Get-Cfg
# Installatie registreren (per Windows-gebruiker, HKCU: geen admin nodig): pad voor Installeer.cmd en vermelding in
# Instellingen > Apps met de huidige versie (ook na een update vanuit het programma). Niet vanuit een git-repo (ontwikkeling).
if (-not $Schermafdruk -and -not (Test-Path (Join-Path $Root '.git'))) {
  try { . (Join-Path $Scripts 'eol_installatie.ps1'); Register-EolInstallatie $Root ('Exact Online-koppeling' + $(if ($script:Cfg.Klant) { " $($script:Cfg.Klant)" })) } catch {}
}
. (Join-Path $Scripts 'eol_taal.ps1')
$script:Taal = Get-EolTaal $script:Cfg
$Klant =if ($script:Cfg.Klant) { $script:Cfg.Klant } else { 'Dealer' }
$Kluis = Join-Path $env:APPDATA "DmsAgent\$($script:Cfg.Prefix)-eol.xml"
$ShareKluis = Join-Path $env:APPDATA "DmsAgent\$($script:Cfg.Prefix)-share.xml"

function ConvertTo-Psd1Waarde($v) {
  if ($null -eq $v) { return "''" }
  if ($v -is [bool]) { if ($v) { return '$true' } else { return '$false' } }
  if ($v -is [int] -or $v -is [long]) { return "$v" }
  if ($v -is [Collections.IDictionary]) {
    $d = foreach ($k in ($v.Keys | Sort-Object)) { "'$("$k" -replace "'", "''")' = $(ConvertTo-Psd1Waarde $v[$k])" }
    return '@{ ' + (@($d) -join '; ') + ' }'
  }
  "'" + ("$v" -replace "'", "''") + "'"
}
function Save-InstellingenBestand([hashtable]$h) {
  $regels = @('# Instellingen van het programma "Exact Online-koppeling" (eol_gui.ps1).', '# Overschrijven klant.psd1. Liefst aanpassen via het programma.', '@{')
  foreach ($k in ($h.Keys | Sort-Object)) { $regels += "  $k = $(ConvertTo-Psd1Waarde $h[$k])" }
  $regels += '}'
  if (Test-Path $InstBestand) { Copy-Item $InstBestand "$InstBestand.vorige" -Force }
  Set-Content -Path $InstBestand -Value $regels -Encoding UTF8
  $script:Cfg = Get-Cfg
}

# ================================================================= XAML
$Stijl = @'
<SolidColorBrush x:Key="Navy" Color="#1F2D6C"/>
<SolidColorBrush x:Key="Accent" Color="#1F2D6C"/>
<SolidColorBrush x:Key="Lijn" Color="#E2E5EE"/>
<SolidColorBrush x:Key="Dof" Color="#5C6379"/>
<Style x:Key="Knop" TargetType="Button">
  <Setter Property="Background" Value="White"/><Setter Property="Foreground" Value="#1B2137"/>
  <Setter Property="BorderBrush" Value="#C9CFE6"/><Setter Property="BorderThickness" Value="1"/>
  <Setter Property="Padding" Value="14,7"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="FontSize" Value="13"/><Setter Property="Cursor" Value="Hand"/>
  <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
    <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
      <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
    </Border>
    <ControlTemplate.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.85"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.4"/></Trigger>
    </ControlTemplate.Triggers>
  </ControlTemplate></Setter.Value></Setter>
</Style>
<Style x:Key="Primair" TargetType="Button" BasedOn="{StaticResource Knop}">
  <Setter Property="Background" Value="#1F2D6C"/><Setter Property="Foreground" Value="White"/><Setter Property="BorderBrush" Value="#1F2D6C"/><Setter Property="FontWeight" Value="SemiBold"/>
</Style>
<Style x:Key="Stop" TargetType="Button" BasedOn="{StaticResource Knop}">
  <Setter Property="Background" Value="#B3261E"/><Setter Property="Foreground" Value="White"/><Setter Property="BorderBrush" Value="#B3261E"/>
</Style>
<Style x:Key="Kaart" TargetType="Border">
  <Setter Property="Background" Value="White"/><Setter Property="CornerRadius" Value="12"/><Setter Property="BorderBrush" Value="#E2E5EE"/>
  <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="20,18"/><Setter Property="Margin" Value="0,0,0,16"/>
  <Setter Property="Effect"><Setter.Value><DropShadowEffect Color="#16204D" BlurRadius="22" ShadowDepth="3" Direction="270" Opacity="0.07"/></Setter.Value></Setter>
</Style>
<Style x:Key="KaartTitel" TargetType="TextBlock"><Setter Property="FontSize" Value="15"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="#1F2D6C"/><Setter Property="Margin" Value="0,0,0,2"/></Style>
<Style x:Key="Uitleg" TargetType="TextBlock"><Setter Property="FontSize" Value="12"/><Setter Property="Foreground" Value="#5C6379"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="Margin" Value="0,0,0,10"/></Style>
<Style x:Key="Lbl" TargetType="TextBlock"><Setter Property="FontSize" Value="12"/><Setter Property="Foreground" Value="#5C6379"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="Margin" Value="0,8,0,3"/></Style>
<Style x:Key="Ico" TargetType="TextBlock"><Setter Property="FontFamily" Value="Segoe MDL2 Assets"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
<Style TargetType="TextBox"><Setter Property="Padding" Value="6,5"/><Setter Property="BorderBrush" Value="#C9CFE6"/><Setter Property="FontSize" Value="13"/></Style>
<Style TargetType="PasswordBox"><Setter Property="Padding" Value="6,5"/><Setter Property="BorderBrush" Value="#C9CFE6"/><Setter Property="FontSize" Value="13"/></Style>
<Style TargetType="CheckBox"><Setter Property="Margin" Value="0,6,0,0"/><Setter Property="FontSize" Value="13"/><Setter Property="Foreground" Value="#1B2137"/><Setter Property="ContentTemplate"><Setter.Value><DataTemplate><TextBlock Text="{Binding}" TextWrapping="Wrap"/></DataTemplate></Setter.Value></Setter></Style>
<Style TargetType="DataGrid">
  <Setter Property="Background" Value="White"/><Setter Property="BorderThickness" Value="0"/><Setter Property="GridLinesVisibility" Value="Horizontal"/>
  <Setter Property="HorizontalGridLinesBrush" Value="#F6F7FA"/><Setter Property="HeadersVisibility" Value="Column"/><Setter Property="RowHeight" Value="30"/>
  <Setter Property="CanUserAddRows" Value="False"/><Setter Property="CanUserDeleteRows" Value="False"/><Setter Property="FontSize" Value="13"/>
  <Setter Property="SelectionMode" Value="Extended"/><Setter Property="RowBackground" Value="White"/><Setter Property="AlternatingRowBackground" Value="#FAFBFD"/>
</Style>
<Style TargetType="DataGridColumnHeader">
  <Setter Property="Background" Value="#EEF0F7"/><Setter Property="Foreground" Value="#5C6379"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="FontSize" Value="12"/>
  <Setter Property="Padding" Value="10,8"/><Setter Property="BorderBrush" Value="#E2E5EE"/><Setter Property="BorderThickness" Value="0,0,0,1"/>
</Style>
<Style TargetType="DataGridCell">
  <Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="10,0"/>
  <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="DataGridCell">
    <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center"/></Border>
  </ControlTemplate></Setter.Value></Setter>
  <Style.Triggers><Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="#D8DEF2"/><Setter Property="Foreground" Value="#1F2D6C"/></Trigger></Style.Triggers>
</Style>
<!-- dunne, afgeronde scrollbalken (geen pijltjes); kleur = Foreground (licht op wit, zie de blauwe vensters voor donker) -->
<Style TargetType="RepeatButton" x:Key="ScrollVlak"><Setter Property="Focusable" Value="False"/><Setter Property="IsTabStop" Value="False"/>
  <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RepeatButton"><Border Background="Transparent"/></ControlTemplate></Setter.Value></Setter></Style>
<Style TargetType="ScrollBar">
  <Setter Property="Width" Value="12"/><Setter Property="MinWidth" Value="12"/><Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="#C3C9DB"/>
  <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar">
    <Border Background="{TemplateBinding Background}" Padding="3,4">
     <Track x:Name="PART_Track" IsDirectionReversed="True">
      <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource ScrollVlak}" Command="ScrollBar.PageUpCommand"/></Track.DecreaseRepeatButton>
      <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource ScrollVlak}" Command="ScrollBar.PageDownCommand"/></Track.IncreaseRepeatButton>
      <Track.Thumb><Thumb><Thumb.Template><ControlTemplate TargetType="Thumb">
        <Border x:Name="t" CornerRadius="3" Background="{Binding Foreground, RelativeSource={RelativeSource AncestorType=ScrollBar}}" Opacity="0.75"/>
        <ControlTemplate.Triggers>
         <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="t" Property="Opacity" Value="1"/></Trigger>
         <Trigger Property="IsDragging" Value="True"><Setter TargetName="t" Property="Opacity" Value="1"/></Trigger>
        </ControlTemplate.Triggers>
       </ControlTemplate></Thumb.Template></Thumb></Track.Thumb>
     </Track>
    </Border>
  </ControlTemplate></Setter.Value></Setter>
  <Style.Triggers><Trigger Property="Orientation" Value="Horizontal">
    <Setter Property="Width" Value="Auto"/><Setter Property="MinWidth" Value="0"/><Setter Property="Height" Value="12"/><Setter Property="MinHeight" Value="12"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar">
     <Border Background="{TemplateBinding Background}" Padding="4,3">
      <Track x:Name="PART_Track">
       <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource ScrollVlak}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton>
       <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource ScrollVlak}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton>
       <Track.Thumb><Thumb><Thumb.Template><ControlTemplate TargetType="Thumb">
        <Border x:Name="t" CornerRadius="3" Background="{Binding Foreground, RelativeSource={RelativeSource AncestorType=ScrollBar}}" Opacity="0.75"/>
        <ControlTemplate.Triggers>
         <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="t" Property="Opacity" Value="1"/></Trigger>
         <Trigger Property="IsDragging" Value="True"><Setter TargetName="t" Property="Opacity" Value="1"/></Trigger>
        </ControlTemplate.Triggers>
       </ControlTemplate></Thumb.Template></Thumb></Track.Thumb>
      </Track>
     </Border>
    </ControlTemplate></Setter.Value></Setter>
  </Trigger></Style.Triggers>
</Style>
<!-- keuzelijst (ComboBox): wit met afgeronde rand en chevron, uitklaplijst als kaart met schaduw -->
<Style x:Key="CmbKnop" TargetType="ToggleButton">
  <Setter Property="Focusable" Value="False"/><Setter Property="ClickMode" Value="Press"/>
  <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
    <Border x:Name="b" Background="White" BorderBrush="#C9CFE6" BorderThickness="1" CornerRadius="4">
      <TextBlock x:Name="pijl" FontFamily="Segoe MDL2 Assets" Text="&#xE70D;" FontSize="10" Foreground="#5C6379" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,11,0"/>
    </Border>
    <ControlTemplate.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="#1F2D6C"/><Setter TargetName="pijl" Property="Foreground" Value="#1F2D6C"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="#1F2D6C"/><Setter TargetName="pijl" Property="Text" Value="&#xE70E;"/><Setter TargetName="pijl" Property="Foreground" Value="#1F2D6C"/></Trigger>
    </ControlTemplate.Triggers>
  </ControlTemplate></Setter.Value></Setter>
</Style>
<Style TargetType="ComboBox">
  <Setter Property="FontSize" Value="13"/><Setter Property="Foreground" Value="#1B2137"/><Setter Property="Padding" Value="10,5,30,5"/>
  <Setter Property="MinHeight" Value="28"/><Setter Property="Cursor" Value="Hand"/><Setter Property="MaxDropDownHeight" Value="320"/>
  <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBox">
    <Grid>
      <ToggleButton Style="{StaticResource CmbKnop}" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"/>
      <ContentPresenter IsHitTestVisible="False" Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"
                        ContentTemplateSelector="{TemplateBinding ItemTemplateSelector}" Margin="{TemplateBinding Padding}" VerticalAlignment="Center" HorizontalAlignment="Left"/>
      <Popup x:Name="PART_Popup" IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="Fade" VerticalOffset="3">
        <Border Margin="0,0,10,12" MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}" MaxHeight="{TemplateBinding MaxDropDownHeight}"
                Background="White" BorderBrush="#E2E5EE" BorderThickness="1" CornerRadius="6" Padding="4">
          <Border.Effect><DropShadowEffect Color="#16204D" BlurRadius="16" ShadowDepth="3" Direction="270" Opacity="0.16"/></Border.Effect>
          <ScrollViewer><ItemsPresenter KeyboardNavigation.DirectionalNavigation="Contained"/></ScrollViewer>
        </Border>
      </Popup>
    </Grid>
    <ControlTemplate.Triggers><Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.5"/></Trigger></ControlTemplate.Triggers>
  </ControlTemplate></Setter.Value></Setter>
</Style>
<Style TargetType="ComboBoxItem">
  <Setter Property="Padding" Value="10,7"/><Setter Property="FontSize" Value="13"/><Setter Property="Foreground" Value="#1B2137"/><Setter Property="Cursor" Value="Hand"/>
  <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBoxItem">
    <Border x:Name="b" Background="Transparent" CornerRadius="4" Padding="{TemplateBinding Padding}"><ContentPresenter/></Border>
    <ControlTemplate.Triggers>
      <Trigger Property="IsSelected" Value="True"><Setter TargetName="b" Property="Background" Value="#D8DEF2"/><Setter Property="Foreground" Value="#1F2D6C"/><Setter Property="FontWeight" Value="SemiBold"/></Trigger>
      <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="b" Property="Background" Value="#EEF0F7"/></Trigger>
    </ControlTemplate.Triggers>
  </ControlTemplate></Setter.Value></Setter>
</Style>
<!-- uitklapmenu (taalknop) in dezelfde stijl -->
<Style x:Key="Menu" TargetType="ContextMenu">
  <Setter Property="HasDropShadow" Value="False"/><Setter Property="VerticalOffset" Value="4"/>
  <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ContextMenu">
    <Border Margin="0,0,10,12" Background="White" BorderBrush="#E2E5EE" BorderThickness="1" CornerRadius="6" Padding="4">
      <Border.Effect><DropShadowEffect Color="#16204D" BlurRadius="16" ShadowDepth="3" Direction="270" Opacity="0.16"/></Border.Effect>
      <StackPanel IsItemsHost="True"/>
    </Border>
  </ControlTemplate></Setter.Value></Setter>
</Style>
<Style x:Key="MenuRegel" TargetType="MenuItem">
  <Setter Property="FontSize" Value="13"/><Setter Property="Foreground" Value="#1B2137"/><Setter Property="Cursor" Value="Hand"/>
  <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="MenuItem">
    <Border x:Name="b" Background="Transparent" CornerRadius="4" Padding="10,7" MinWidth="160">
      <DockPanel>
        <TextBlock x:Name="v" DockPanel.Dock="Right" FontFamily="Segoe MDL2 Assets" Text="&#xE73E;" FontSize="11" Foreground="#1F2D6C" VerticalAlignment="Center" Margin="14,0,0,0" Visibility="Hidden"/>
        <ContentPresenter ContentSource="Header" VerticalAlignment="Center"/>
      </DockPanel>
    </Border>
    <ControlTemplate.Triggers>
      <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="b" Property="Background" Value="#EEF0F7"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter TargetName="v" Property="Visibility" Value="Visible"/><Setter Property="Foreground" Value="#1F2D6C"/><Setter Property="FontWeight" Value="SemiBold"/></Trigger>
    </ControlTemplate.Triggers>
  </ControlTemplate></Setter.Value></Setter>
</Style>
'@

$HoofdXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Exact Online-koppeling" Width="1280" Height="820" MinWidth="1050" MinHeight="660" Background="#F6F7FA"
        FontFamily="Segoe UI" WindowStartupLocation="CenterScreen" UseLayoutRounding="True">
 <Window.Resources>
  <!--STIJL-->
  <Style TargetType="TabControl">
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabControl">
    <DockPanel>
     <Border DockPanel.Dock="Top" Background="White" BorderBrush="#E2E5EE" BorderThickness="0,0,0,1" Padding="20,0"><TabPanel IsItemsHost="True"/></Border>
     <ContentPresenter ContentSource="SelectedContent" Margin="20,16,20,12"/>
    </DockPanel>
   </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style TargetType="TabItem">
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabItem">
    <Border x:Name="b" Padding="16,12,16,9" Margin="0,0,6,0" Background="Transparent" BorderThickness="0,0,0,3" BorderBrush="Transparent" Cursor="Hand" TextElement.Foreground="#5C6379" TextElement.FontSize="14">
     <ContentPresenter ContentSource="Header"/>
    </Border>
    <ControlTemplate.Triggers>
     <Trigger Property="IsSelected" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="#DCB53F"/><Setter TargetName="b" Property="TextElement.Foreground" Value="#1F2D6C"/><Setter TargetName="b" Property="TextElement.FontWeight" Value="SemiBold"/></Trigger>
     <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="TextElement.Foreground" Value="#1F2D6C"/></Trigger>
    </ControlTemplate.Triggers>
   </ControlTemplate></Setter.Value></Setter>
  </Style>
 </Window.Resources>
 <DockPanel>
  <!-- kop -->
  <Border DockPanel.Dock="Top" Background="#1F2D6C" Padding="22,14">
   <DockPanel>
    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
     <Button x:Name="btnNieuweVersie" Cursor="Hand" Background="Transparent" BorderThickness="0" Padding="0" Margin="8,0,0,0" Visibility="Collapsed" ToolTip="Nieuwe versie installeren">
      <Button.Template><ControlTemplate TargetType="Button"><Border x:Name="b" CornerRadius="13" Background="#DCB53F" Padding="12,5"><ContentPresenter/></Border>
       <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="#E8C65A"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Button.Template>
      <StackPanel Orientation="Horizontal"><TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE896;" Foreground="#1F2D6C" FontSize="12" Margin="0,0,7,0" VerticalAlignment="Center"/><TextBlock x:Name="lblNieuweVersie" Foreground="#1F2D6C" FontSize="12" FontWeight="SemiBold"/></StackPanel>
     </Button>
     <Button x:Name="btnTaal" Cursor="Hand" Background="Transparent" BorderThickness="0" Padding="0" Margin="8,0,0,0" ToolTip="Taal van het programma">
      <Button.Template><ControlTemplate TargetType="Button"><Border x:Name="b" CornerRadius="13" Background="#16204D" Padding="12,5"><ContentPresenter/></Border>
       <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="#2A3A85"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Button.Template>
      <StackPanel Orientation="Horizontal"><TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE774;" Foreground="#DCB53F" FontSize="12" Margin="0,0,7,0" VerticalAlignment="Center"/><TextBlock x:Name="lblTaal" Foreground="#EEF0F7" FontSize="12" FontWeight="SemiBold"/></StackPanel>
     </Button>
     <Border CornerRadius="13" Background="#16204D" Padding="12,5" Margin="8,0,0,0">
      <StackPanel Orientation="Horizontal"><Ellipse x:Name="dotShare" Width="9" Height="9" Fill="#8188A0" Margin="0,0,8,0" VerticalAlignment="Center"/><TextBlock x:Name="lblShare" Foreground="#EEF0F7" FontSize="12" Text="GDS-share"/></StackPanel>
     </Border>
     <Border CornerRadius="13" Background="#16204D" Padding="12,5" Margin="8,0,0,0">
      <StackPanel Orientation="Horizontal"><Ellipse x:Name="dotExact" Width="9" Height="9" Fill="#8188A0" Margin="0,0,8,0" VerticalAlignment="Center"/><TextBlock x:Name="lblExact" Foreground="#EEF0F7" FontSize="12" Text="Exact Online"/></StackPanel>
     </Border>
    </StackPanel>
    <StackPanel Orientation="Horizontal">
     <ContentControl x:Name="logoHost" Height="48" Margin="0,0,18,0" VerticalAlignment="Center" Focusable="False"/>
     <Border Width="1" Height="34" Background="#DCB53F" Opacity="0.6" Margin="0,0,18,0" VerticalAlignment="Center"/>
     <StackPanel VerticalAlignment="Center">
      <TextBlock Foreground="White" FontSize="20" FontWeight="SemiBold"><Run Text="GDS"/><Run Text="  &#x2192;  " Foreground="#DCB53F"/><Run Text="Exact Online"/></TextBlock>
      <TextBlock x:Name="lblSub" Foreground="#C9CFE6" FontSize="12" Margin="0,1,0,0"/>
     </StackPanel>
    </StackPanel>
   </DockPanel>
  </Border>
  <Border DockPanel.Dock="Top" Height="3"><Border.Background><LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#1F2D6C" Offset="0"/><GradientStop Color="#DCB53F" Offset="1"/></LinearGradientBrush></Border.Background></Border>
  <!-- voet -->
  <Border DockPanel.Dock="Bottom" Background="White" BorderBrush="#E2E5EE" BorderThickness="0,1,0,0" Padding="20,6">
   <DockPanel>
    <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
     <Button x:Name="btnUpdate" Cursor="Hand" Background="Transparent" BorderThickness="0" Padding="0" Margin="0,0,14,0" ToolTip="Controleren op een nieuwe versie">
      <Button.Template><ControlTemplate TargetType="Button"><ContentPresenter/></ControlTemplate></Button.Template>
      <TextBlock x:Name="lblVersie" Foreground="#1F2D6C" FontSize="11" TextDecorations="Underline"/>
     </Button>
     <TextBlock Text="IT Partner" Foreground="#8188A0" FontSize="11"/>
    </StackPanel>
    <TextBlock x:Name="lblVoet" Foreground="#5C6379" FontSize="12" Text="Klaar."/>
   </DockPanel>
  </Border>

  <TabControl x:Name="tabs">
   <!-- ============================================================ VERWERKEN -->
   <TabItem x:Name="tabVerwerken" Header="Verwerken">
    <Grid>
     <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*" MinHeight="120"/><RowDefinition Height="10"/><RowDefinition Height="290" MinHeight="150"/></Grid.RowDefinitions>
     <Border x:Name="bnrWelkom" Visibility="Collapsed" Background="#FBF3DD" BorderBrush="#DCB53F" BorderThickness="1" CornerRadius="6" Padding="14,10" Margin="0,0,0,12">
      <DockPanel><Button x:Name="btnNaarInst" DockPanel.Dock="Right" Style="{StaticResource Knop}" Content="Naar instellingen" Margin="12,0,0,0"/>
      <TextBlock x:Name="txtWelkom" TextWrapping="Wrap" Foreground="#6B4E00" VerticalAlignment="Center"/></DockPanel>
     </Border>
     <DockPanel Grid.Row="1" Margin="0,0,0,10" LastChildFill="False">
      <Button x:Name="btnOphalen" Style="{StaticResource Knop}"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE72C;"/><TextBlock Text="Bestanden ophalen"/></StackPanel></Button>
      <Button x:Name="btnAlles" Style="{StaticResource Knop}" Content="Alles aanvinken"/>
      <Button x:Name="btnNiets" Style="{StaticResource Knop}" Content="Niets"/>
      <Button x:Name="btnBekijk" Style="{StaticResource Knop}"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE890;"/><TextBlock Text="Inhoud bekijken"/></StackPanel></Button>
      <Button x:Name="btnBewerk" Style="{StaticResource Knop}" Visibility="Collapsed" ToolTip="Velden in het bestand aanpassen voor het naar Exact gaat"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE70F;"/><TextBlock Text="Bestand bewerken"/></StackPanel></Button>
      <Button x:Name="btnUpload" DockPanel.Dock="Right" Style="{StaticResource Primair}" Margin="0"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE898;"/><TextBlock Text="Naar Exact sturen"/></StackPanel></Button>
      <Button x:Name="btnProef" DockPanel.Dock="Right" Style="{StaticResource Knop}"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE9D9;"/><TextBlock Text="Proef (niets wijzigen)"/></StackPanel></Button>
      <Button x:Name="btnStop" DockPanel.Dock="Right" Style="{StaticResource Stop}" Visibility="Collapsed"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE71A;"/><TextBlock Text="Stoppen"/></StackPanel></Button>
      <TextBlock x:Name="lblTeller" DockPanel.Dock="Right" VerticalAlignment="Center" Margin="0,0,16,0" Foreground="#5C6379"/>
     </DockPanel>
     <Border Grid.Row="2" Style="{StaticResource Kaart}" Padding="0" Margin="0">
      <Grid>
       <DataGrid x:Name="dgBestanden" AutoGenerateColumns="False" IsReadOnly="True">
        <DataGrid.Columns>
         <DataGridTemplateColumn Header="" Width="42"><DataGridTemplateColumn.CellTemplate><DataTemplate>
          <CheckBox IsChecked="{Binding Kies, UpdateSourceTrigger=PropertyChanged}" IsEnabled="{Binding Kiesbaar}" HorizontalAlignment="Center" Margin="0"/>
         </DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
         <DataGridTemplateColumn Header="Soort" Width="70" SortMemberPath="Soort"><DataGridTemplateColumn.CellTemplate><DataTemplate>
          <Border Background="{Binding SoortKleur}" CornerRadius="3" Padding="7,2" HorizontalAlignment="Left"><TextBlock Text="{Binding Soort}" Foreground="White" FontSize="11" FontWeight="Bold"/></Border>
         </DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
         <DataGridTextColumn Header="Dealer" Binding="{Binding Dealer}" Width="Auto" MinWidth="80"/>
         <DataGridTextColumn Header="Administratie" Binding="{Binding Administratie}" Width="200"/>
         <DataGridTextColumn Header="Bestand" Binding="{Binding Bestand}" Width="*"/>
         <DataGridTextColumn Header="Datum" Binding="{Binding Datum}" Width="130"/>
         <DataGridTextColumn Header="Inhoud" Binding="{Binding Aantal}" Width="120"/>
         <DataGridTextColumn Header="kB" Binding="{Binding Kb}" Width="60"/>
         <DataGridTemplateColumn Header="Status" Width="230" SortMemberPath="Status"><DataGridTemplateColumn.CellTemplate><DataTemplate>
          <TextBlock Text="{Binding Status}" Foreground="{Binding StatusKleur}" FontWeight="SemiBold" TextTrimming="CharacterEllipsis"/>
         </DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
        </DataGrid.Columns>
       </DataGrid>
       <TextBlock x:Name="lblLeeg" Text="Klik op 'Bestanden ophalen' om de ACC- en MUT-bestanden op de GDS-share te bekijken." Foreground="#8188A0" FontSize="14" HorizontalAlignment="Center" VerticalAlignment="Center" IsHitTestVisible="False"/>
      </Grid>
     </Border>
     <GridSplitter Grid.Row="3" HorizontalAlignment="Stretch" Background="Transparent" ResizeDirection="Rows"/>
     <Grid Grid.Row="4">
      <Grid.ColumnDefinitions><ColumnDefinition Width="5*"/><ColumnDefinition Width="14"/><ColumnDefinition Width="6*"/></Grid.ColumnDefinitions>
      <Border Style="{StaticResource Kaart}" Margin="0" Padding="0" Background="#1F2D6C" BorderBrush="#1F2D6C">
       <DockPanel>
        <TextBlock DockPanel.Dock="Top" Text="VERLOOP" Foreground="#C9CFE6" FontSize="11" FontWeight="SemiBold" Margin="14,10,0,4"/>
        <TextBox x:Name="txtLog" Background="Transparent" Foreground="#EEF0F7" BorderThickness="0" FontFamily="Consolas" FontSize="12" IsReadOnly="True" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Padding="10,0,10,10"><TextBox.Resources><Style TargetType="ScrollBar" BasedOn="{StaticResource {x:Type ScrollBar}}"><Setter Property="Foreground" Value="#8E9AD0"/></Style><SolidColorBrush x:Key="{x:Static SystemColors.ControlBrushKey}" Color="Transparent"/></TextBox.Resources></TextBox>
       </DockPanel>
      </Border>
      <Border Grid.Column="2" Style="{StaticResource Kaart}" Margin="0" Padding="0">
       <DockPanel>
        <Border x:Name="bnrResultaat" DockPanel.Dock="Top" Padding="14,11" CornerRadius="6,6,0,0" Background="#EEF0F7">
         <StackPanel>
          <TextBlock x:Name="txtResultaat" TextWrapping="Wrap" FontWeight="SemiBold" Foreground="#5C6379" Text="Het resultaat verschijnt hier na een proef of een verwerking."/>
          <TextBlock x:Name="txtResultaatSub" FontSize="12" Foreground="#5C6379" Margin="0,3,0,0" Visibility="Collapsed"/>
          <Grid x:Name="pnlVoortgang" Margin="0,10,0,2" Visibility="Collapsed">
           <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
           <DockPanel>
            <TextBlock x:Name="icoBezig" FontFamily="Segoe MDL2 Assets" Text="&#xE895;" Foreground="#1F2D6C" FontSize="14" Margin="0,0,9,0" VerticalAlignment="Center" RenderTransformOrigin="0.5,0.5">
             <TextBlock.RenderTransform><RotateTransform/></TextBlock.RenderTransform>
             <TextBlock.Triggers><EventTrigger RoutedEvent="Loaded"><BeginStoryboard><Storyboard RepeatBehavior="Forever"><DoubleAnimation Storyboard.TargetProperty="(UIElement.RenderTransform).(RotateTransform.Angle)" From="0" To="360" Duration="0:0:1.4"/></Storyboard></BeginStoryboard></EventTrigger></TextBlock.Triggers>
            </TextBlock>
            <TextBlock x:Name="txtKlok" DockPanel.Dock="Right" FontSize="13" FontWeight="SemiBold" Foreground="#1F2D6C" VerticalAlignment="Center" Margin="10,0,0,0" Text="0:00"/>
            <TextBlock x:Name="txtStap" FontSize="13" Foreground="#1F2D6C" VerticalAlignment="Center" TextTrimming="CharacterEllipsis" Text="Starten ..."/>
           </DockPanel>
           <Border x:Name="trkVoortgang" Grid.Row="1" Height="6" CornerRadius="3" Background="#D9DDEA" Margin="0,9,0,0">
            <Border x:Name="barVoortgang" HorizontalAlignment="Left" Width="0" CornerRadius="3">
             <Border.Background><LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#1F2D6C" Offset="0"/><GradientStop Color="#3D63DD" Offset="1"/></LinearGradientBrush></Border.Background>
            </Border>
           </Border>
           <TextBlock x:Name="txtDetail" Grid.Row="2" FontSize="12" Foreground="#5C6379" Margin="0,6,0,0" TextTrimming="CharacterEllipsis"/>
          </Grid>
         </StackPanel>
        </Border>
        <WrapPanel DockPanel.Dock="Bottom" Margin="12,8,12,4"><!-- WrapPanel: in het Frans passen de knoppen niet naast elkaar bij een smal venster -->
         <Button x:Name="btnMail" Style="{StaticResource Knop}" Margin="0,0,8,6" IsEnabled="False"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE715;"/><TextBlock Text="Mailen"/></StackPanel></Button>
         <Button x:Name="btnProefBekijk" Style="{StaticResource Knop}" Margin="0,0,8,6" Content="Proefboekingen bekijken" IsEnabled="False"/>
         <Button x:Name="btnLogOpen" Style="{StaticResource Knop}" Margin="0,0,8,6" Content="Volledige log" IsEnabled="False"/>
         <Button x:Name="btnKopieer" Style="{StaticResource Knop}" Margin="0,0,8,6" IsEnabled="False" ToolTip="Resultaat en fouten kopiëren, om te plakken in een mail of ticket"><StackPanel Orientation="Horizontal"><TextBlock x:Name="icoKopieer" Style="{StaticResource Ico}" Text="&#xE8C8;"/><TextBlock x:Name="lblKopieer" Text="Kopiëren"/></StackPanel></Button>
        </WrapPanel>
        <ScrollViewer VerticalScrollBarVisibility="Auto">
         <StackPanel>
         <Border x:Name="pnlNieuw" BorderBrush="#17683F" BorderThickness="4,0,0,0" Background="#E7F4EC" CornerRadius="3" Padding="12,8" Margin="12,10,12,0" Visibility="Collapsed">
          <StackPanel>
           <TextBlock x:Name="txtNieuw" FontWeight="SemiBold" Foreground="#17683F" TextWrapping="Wrap"/>
           <TextBlock x:Name="txtNieuwLijst" Foreground="#1B2137" FontSize="12" TextWrapping="Wrap" Margin="0,4,0,0"/>
           <Button x:Name="btnNieuwBekijk" Style="{StaticResource Knop}" HorizontalAlignment="Left" Margin="0,8,0,0" Background="#17683F" BorderBrush="#17683F" Foreground="White" FontWeight="SemiBold"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE716;"/><TextBlock Text="Klanten bekijken"/></StackPanel></Button>
          </StackPanel>
         </Border>
         <ItemsControl x:Name="lstFouten" Margin="12,10,12,0">
          <ItemsControl.ItemTemplate><DataTemplate>
           <Border BorderBrush="#B3261E" BorderThickness="4,0,0,0" Background="#FDECEB" CornerRadius="3" Padding="12,8" Margin="0,0,0,8">
            <StackPanel>
             <TextBlock Text="{Binding Kop}" FontWeight="SemiBold" Foreground="#1B2137" TextWrapping="Wrap"/>
             <TextBlock Text="{Binding Bestand}" Foreground="#5C6379" FontSize="11" Margin="0,1,0,4"/>
             <TextBlock Text="{Binding Melding}" Foreground="#8C1D17" TextWrapping="Wrap" FontSize="12"/>
             <TextBlock TextWrapping="Wrap" FontSize="12" Margin="0,6,0,0" Foreground="#1B2137"><Run Text="Wat te doen: " FontWeight="SemiBold"/><Run Text="{Binding Uitleg, Mode=OneWay}"/></TextBlock>
            </StackPanel>
           </Border>
          </DataTemplate></ItemsControl.ItemTemplate>
         </ItemsControl>
         </StackPanel>
        </ScrollViewer>
       </DockPanel>
      </Border>
     </Grid>
    </Grid>
   </TabItem>

   <!-- ============================================================ AIM-RAPPORT (Volvo) -->
   <TabItem x:Name="tabAim" Header="AIM-rapport">
    <Grid>
     <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
     <ScrollViewer VerticalScrollBarVisibility="Auto">
      <StackPanel Margin="0,0,6,0">
       <Border Style="{StaticResource Kaart}">
        <StackPanel>
         <TextBlock Style="{StaticResource KaartTitel}" Text="AIM-bestand maken"/>
         <TextBlock Style="{StaticResource Uitleg}" Text="Saldi per grootboekrekening, kostenplaats en dagboek uit Exact Online in het AIM-formaat van Volvo (AIM_&lt;BM-code&gt;_&lt;periode&gt;.TXT), zoals de oude EOLtoGDS-tool. Er wordt enkel gelezen in Exact: niets geboekt of gewijzigd. Naast het TXT-bestand komt een CSV om in de rapportering (Excel, blad AIM extract) te plakken."/>
         <TextBlock Style="{StaticResource Lbl}" Text="Exact-administratie"/>
         <DockPanel>
          <Button x:Name="btnAimJaren" DockPanel.Dock="Right" Style="{StaticResource Knop}" Margin="8,0,0,0" ToolTip="Boekjaren en periodes opnieuw ophalen uit Exact"><TextBlock Style="{StaticResource Ico}" Text="&#xE72C;" Margin="0"/></Button>
          <ComboBox x:Name="cmbAimAdmin" DisplayMemberPath="Tekst" SelectedValuePath="Code" VerticalContentAlignment="Center"/>
         </DockPanel>
         <Grid>
          <Grid.ColumnDefinitions><ColumnDefinition Width="4*"/><ColumnDefinition Width="10"/><ColumnDefinition Width="3*"/><ColumnDefinition Width="10"/><ColumnDefinition Width="3*"/></Grid.ColumnDefinitions>
          <StackPanel><TextBlock Style="{StaticResource Lbl}" Text="Boekjaar"/><ComboBox x:Name="cmbAimJaar" DisplayMemberPath="Tekst"/></StackPanel>
          <StackPanel Grid.Column="2"><TextBlock Style="{StaticResource Lbl}" Text="Van periode"/><ComboBox x:Name="cmbAimVan" DisplayMemberPath="Tekst"/></StackPanel>
          <StackPanel Grid.Column="4"><TextBlock Style="{StaticResource Lbl}" Text="Tot en met periode"/><ComboBox x:Name="cmbAimTot" DisplayMemberPath="Tekst"/></StackPanel>
         </Grid>
         <TextBlock Style="{StaticResource Lbl}" Text="AIM-periode in het bestand (MMJJ)"/>
         <TextBox x:Name="txtAimPeriode" Width="120" HorizontalAlignment="Left"/>
         <TextBlock x:Name="lblAimPeriode" Style="{StaticResource Uitleg}" Margin="0,4,0,0" Text="Standaard maand en jaar van het einde van de laatste periode (bv. 31-03-2026 = 0326)."/>
         <TextBlock Style="{StaticResource Lbl}" Text="Map voor het AIM-bestand"/>
         <DockPanel>
          <Button x:Name="btnAimKiesMap" DockPanel.Dock="Right" Style="{StaticResource Knop}" Margin="8,0,0,0" Content="Bladeren"/>
          <TextBox x:Name="txtAimMap"/>
         </DockPanel>
         <StackPanel Orientation="Horizontal" Margin="0,14,0,0">
          <Button x:Name="btnAimMaak" Style="{StaticResource Primair}"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE9F9;"/><TextBlock Text="AIM-bestand maken"/></StackPanel></Button>
         </StackPanel>
        </StackPanel>
       </Border>
       <Border Style="{StaticResource Kaart}">
        <StackPanel>
         <TextBlock Style="{StaticResource KaartTitel}" Text="AIM-instellingen voor deze administratie"/>
         <TextBlock Style="{StaticResource Uitleg}" Text="De BM-code van de dealer bij Volvo en de Exact-dagboeken waarvan de boekingen op rekeningen 8xxxxx apart moeten staan (INI, CLA, CON). Andere dagboeken komen als G/L in het bestand."/>
         <Grid>
          <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="10"/><ColumnDefinition Width="*"/><ColumnDefinition Width="10"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
          <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
          <StackPanel><TextBlock Style="{StaticResource Lbl}" Text="BM-code"/><TextBox x:Name="txtAimBM"/></StackPanel>
          <StackPanel Grid.Column="2"><TextBlock Style="{StaticResource Lbl}" Text="Sleutellengte"/><TextBox x:Name="txtAimSleutel"/></StackPanel>
          <StackPanel Grid.Column="4"><TextBlock Style="{StaticResource Lbl}" Text="Munt"/><TextBox x:Name="txtAimMunt"/></StackPanel>
          <StackPanel Grid.Row="1"><TextBlock Style="{StaticResource Lbl}" Text="Dagboek INI"/><TextBox x:Name="txtAimINI"/></StackPanel>
          <StackPanel Grid.Row="1" Grid.Column="2"><TextBlock Style="{StaticResource Lbl}" Text="Dagboek CLA"/><TextBox x:Name="txtAimCLA"/></StackPanel>
          <StackPanel Grid.Row="1" Grid.Column="4"><TextBlock Style="{StaticResource Lbl}" Text="Dagboek CON"/><TextBox x:Name="txtAimCON"/></StackPanel>
         </Grid>
         <StackPanel Orientation="Horizontal" Margin="0,12,0,0">
          <Button x:Name="btnAimBewaar" Style="{StaticResource Knop}"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE74E;"/><TextBlock Text="AIM-instellingen opslaan"/></StackPanel></Button>
          <TextBlock x:Name="lblAimBewaard" VerticalAlignment="Center" Foreground="#17683F"/>
         </StackPanel>
        </StackPanel>
       </Border>
      </StackPanel>
     </ScrollViewer>
     <Grid Grid.Column="2">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
      <Border Style="{StaticResource Kaart}" Padding="0">
       <DockPanel>
        <Border x:Name="bnrAim" DockPanel.Dock="Top" Padding="14,11" CornerRadius="6,6,0,0" Background="#EEF0F7">
         <StackPanel>
          <TextBlock x:Name="txtAimResultaat" TextWrapping="Wrap" FontWeight="SemiBold" Foreground="#5C6379" Text="Het resultaat verschijnt hier nadat het AIM-bestand gemaakt is."/>
          <TextBlock x:Name="txtAimResultaatSub" FontSize="12" Foreground="#5C6379" Margin="0,3,0,0" TextWrapping="Wrap" Visibility="Collapsed"/>
         </StackPanel>
        </Border>
        <WrapPanel Margin="12,10,12,4">
         <Button x:Name="btnAimBekijk" Style="{StaticResource Knop}" Margin="0,0,8,6" IsEnabled="False"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE890;"/><TextBlock Text="Inhoud bekijken"/></StackPanel></Button>
         <Button x:Name="btnAimExcel" Style="{StaticResource Knop}" Margin="0,0,8,6" IsEnabled="False" ToolTip="De CSV (sleutel;bedrag) openen, om in de rapportering te plakken"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE9F9;"/><TextBlock Text="CSV openen"/></StackPanel></Button>
         <Button x:Name="btnAimOpen" Style="{StaticResource Knop}" Margin="0,0,8,6" IsEnabled="False" Content="TXT openen"/>
         <Button x:Name="btnAimMapOpen" Style="{StaticResource Knop}" Margin="0,0,8,6" Content="Map openen"/>
        </WrapPanel>
       </DockPanel>
      </Border>
      <Border Grid.Row="1" Style="{StaticResource Kaart}" Margin="0" Padding="0" Background="#1F2D6C" BorderBrush="#1F2D6C">
       <DockPanel>
        <TextBlock DockPanel.Dock="Top" Text="VERLOOP" Foreground="#C9CFE6" FontSize="11" FontWeight="SemiBold" Margin="14,10,0,4"/>
        <TextBox x:Name="txtAimLog" Background="Transparent" Foreground="#EEF0F7" BorderThickness="0" FontFamily="Consolas" FontSize="12" IsReadOnly="True" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Padding="10,0,10,10"><TextBox.Resources><Style TargetType="ScrollBar" BasedOn="{StaticResource {x:Type ScrollBar}}"><Setter Property="Foreground" Value="#8E9AD0"/></Style><SolidColorBrush x:Key="{x:Static SystemColors.ControlBrushKey}" Color="Transparent"/></TextBox.Resources></TextBox>
       </DockPanel>
      </Border>
     </Grid>
    </Grid>
   </TabItem>

   <!-- ============================================================ KREDIETCONTROLE (Exact -> GDS, "EOL to GDS" van de oude tool) -->
   <TabItem x:Name="tabKrediet" Header="Kredietcontrole (naar GDS)">
    <Grid>
     <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
     <ScrollViewer VerticalScrollBarVisibility="Auto">
      <StackPanel Margin="0,0,6,0">
       <Border Style="{StaticResource Kaart}">
        <StackPanel>
         <TextBlock Style="{StaticResource KaartTitel}" Text="Kredietcontrole naar GDS"/>
         <TextBlock Style="{StaticResource Uitleg}" Text="Zoals de knop 'EOL to GDS' van de oude tool: per klant de kredietlimiet en het openstaande saldo uit Exact Online naar de GDS-share, zodat Volvo/GDS het krediet van de klant kan controleren. Er komt een Creditcheck.txt (formaat van de oude tool) en een XML-bestand. Er wordt enkel gelezen in Exact."/>
         <TextBlock Style="{StaticResource Lbl}" Text="Map op de GDS-share voor de kredietcontrole (bv. \\server\...\eol\credit)"/>
         <TextBox x:Name="txtKredietMap"/>
         <TextBlock Style="{StaticResource Uitleg}" Margin="0,4,0,0" Text="Leeg = er gaat niets naar GDS. Na een verwerking wordt de kredietcontrole ook automatisch één keer per dag gestuurd."/>
         <WrapPanel Margin="0,12,0,-6">
          <Button x:Name="btnKredietBewaar" Style="{StaticResource Knop}" Margin="0,0,8,6"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE74E;"/><TextBlock Text="Map opslaan"/></StackPanel></Button>
          <Button x:Name="btnKredietProef" Style="{StaticResource Knop}" Margin="0,0,8,6" ToolTip="Bestanden maken in de map werk van het programma, niet naar GDS"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE9D9;"/><TextBlock Text="Proef (niet naar GDS)"/></StackPanel></Button>
          <Button x:Name="btnKredietStuur" Style="{StaticResource Primair}" Margin="0,0,8,6"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE898;"/><TextBlock Text="Kredietcontrole naar GDS sturen"/></StackPanel></Button>
         </WrapPanel>
        </StackPanel>
       </Border>
      </StackPanel>
     </ScrollViewer>
     <Grid Grid.Column="2">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
      <Border Style="{StaticResource Kaart}" Padding="0">
       <DockPanel>
        <Border x:Name="bnrKrediet" DockPanel.Dock="Top" Padding="14,11" CornerRadius="6,6,0,0" Background="#EEF0F7">
         <StackPanel>
          <TextBlock x:Name="txtKredietResultaat" TextWrapping="Wrap" FontWeight="SemiBold" Foreground="#5C6379" Text="Het resultaat verschijnt hier na een proef of na het sturen."/>
          <TextBlock x:Name="txtKredietResultaatSub" FontSize="12" Foreground="#5C6379" Margin="0,3,0,0" TextWrapping="Wrap" Visibility="Collapsed"/>
         </StackPanel>
        </Border>
        <WrapPanel Margin="12,10,12,4">
         <Button x:Name="btnKredietBekijk" Style="{StaticResource Knop}" Margin="0,0,8,6" IsEnabled="False"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE890;"/><TextBlock Text="Inhoud bekijken"/></StackPanel></Button>
         <Button x:Name="btnKredietMapOpen" Style="{StaticResource Knop}" Margin="0,0,8,6" IsEnabled="False" Content="Map openen"/>
        </WrapPanel>
       </DockPanel>
      </Border>
      <Border Grid.Row="1" Style="{StaticResource Kaart}" Margin="0" Padding="0" Background="#1F2D6C" BorderBrush="#1F2D6C">
       <DockPanel>
        <TextBlock DockPanel.Dock="Top" Text="VERLOOP" Foreground="#C9CFE6" FontSize="11" FontWeight="SemiBold" Margin="14,10,0,4"/>
        <TextBox x:Name="txtKredietLog" Background="Transparent" Foreground="#EEF0F7" BorderThickness="0" FontFamily="Consolas" FontSize="12" IsReadOnly="True" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Padding="10,0,10,10"><TextBox.Resources><Style TargetType="ScrollBar" BasedOn="{StaticResource {x:Type ScrollBar}}"><Setter Property="Foreground" Value="#8E9AD0"/></Style><SolidColorBrush x:Key="{x:Static SystemColors.ControlBrushKey}" Color="Transparent"/></TextBox.Resources></TextBox>
       </DockPanel>
      </Border>
     </Grid>
    </Grid>
   </TabItem>
   <!-- ============================================================ INSTELLINGEN -->
   <TabItem x:Name="tabInstellingen" Header="Instellingen">
    <DockPanel>
     <Border DockPanel.Dock="Bottom" Padding="0,10,0,0">
      <DockPanel LastChildFill="False">
       <Button x:Name="btnBewaar" DockPanel.Dock="Right" Style="{StaticResource Primair}" Margin="0"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE74E;"/><TextBlock Text="Instellingen opslaan"/></StackPanel></Button>
       <TextBlock x:Name="lblBewaard" DockPanel.Dock="Right" VerticalAlignment="Center" Foreground="#17683F" Margin="0,0,14,0"/>
      </DockPanel>
     </Border>
     <ScrollViewer VerticalScrollBarVisibility="Auto">
      <Grid Margin="0,0,6,0">
       <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
       <StackPanel>
        <Border Style="{StaticResource Kaart}">
         <StackPanel>
          <TextBlock Style="{StaticResource KaartTitel}" Text="1. GDS-share (Volvo)"/>
          <TextBlock Style="{StaticResource Uitleg}" Text="Waar Volvo de ACC- (klanten) en MUT-bestanden (boekingen) klaarzet. Het programma meldt zelf aan op de share met de gebruiker en het wachtwoord hieronder: in Windows (Verkenner, netwerklocatie, stationsletter) hoeft niets aangemaakt of gekoppeld te worden. Het wachtwoord wordt versleuteld bewaard voor deze Windows-gebruiker."/>
          <Border x:Name="bnrShareHint" Visibility="Collapsed" Background="#FBF3DD" BorderBrush="#DCB53F" BorderThickness="1" CornerRadius="6" Padding="10,8" Margin="0,0,0,10">
           <TextBlock x:Name="txtShareHint" TextWrapping="Wrap" Foreground="#6B4E00"/></Border>
          <TextBlock Style="{StaticResource Lbl}" Text="Share (hier wordt op aangemeld)"/><TextBox x:Name="txtShare"/>
          <TextBlock Style="{StaticResource Lbl}" Text="Map met de ACC/MUT-bestanden"/><TextBox x:Name="txtEolMap"/>
          <TextBlock Style="{StaticResource Lbl}" Text="Gebruiker voor de share (bv. GDSBE\gebruiker)"/><TextBox x:Name="txtShareGebr"/>
          <TextBlock Style="{StaticResource Lbl}" Text="Wachtwoord"/>
          <DockPanel>
           <Button x:Name="btnSharePwOog" DockPanel.Dock="Right" Style="{StaticResource Knop}" Margin="6,0,0,0" Padding="10,0" ToolTip="Wachtwoord tonen"><TextBlock x:Name="icoSharePwOog" FontFamily="Segoe MDL2 Assets" Text="&#xE7B3;" VerticalAlignment="Center"/></Button>
           <Grid><PasswordBox x:Name="pwdShare"/><TextBlock x:Name="stipShare" Text="&#x25CF;&#x25CF;&#x25CF;&#x25CF;&#x25CF;" Foreground="#5C6379" FontSize="13" Margin="8,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Visibility="Collapsed"/><TextBox x:Name="txtSharePw" Visibility="Collapsed"/></Grid>
          </DockPanel>
          <TextBlock x:Name="lblShareKluis" Style="{StaticResource Uitleg}" Margin="0,4,0,8"/>
          <StackPanel Orientation="Horizontal"><Button x:Name="btnShareTest" Style="{StaticResource Knop}" Content="Opslaan en verbinding testen"/></StackPanel>
         </StackPanel>
        </Border>
        <Border Style="{StaticResource Kaart}">
         <StackPanel>
          <DockPanel>
           <Button x:Name="btnHulpAppVraag" DockPanel.Dock="Right" Cursor="Hand" Width="26" Height="26" VerticalAlignment="Top" ToolTip="Hoe maak ik deze app aan in Exact?">
            <Button.Template><ControlTemplate TargetType="Button"><Border x:Name="b" Background="#EEF0F7" BorderBrush="#C9CFE3" BorderThickness="1" CornerRadius="13"><TextBlock Text="?" FontWeight="Bold" FontSize="14" Foreground="#1F2D6C" HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
             <ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="#DCB53F"/><Setter TargetName="b" Property="BorderBrush" Value="#DCB53F"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Button.Template>
           </Button>
           <TextBlock Style="{StaticResource KaartTitel}" Text="2. Exact Online-app"/>
          </DockPanel>
          <TextBlock Style="{StaticResource Uitleg}" Text="Maak eenmalig een app aan in Exact Online (Import/Export &gt; App-registraties) en neem de Client ID en het Client secret hier over. De Redirect URI moet letter voor letter gelijk zijn aan die in Exact."/>
          <TextBlock Style="{StaticResource Lbl}" Text="Exact-omgeving"/><TextBox x:Name="txtEolUrl"/>
          <TextBlock Style="{StaticResource Lbl}" Text="Client ID"/><TextBox x:Name="txtClientId"/>
          <TextBlock Style="{StaticResource Lbl}" Text="Client secret"/><Grid><PasswordBox x:Name="pwdSecret"/><TextBlock x:Name="stipSecret" Text="&#x25CF;&#x25CF;&#x25CF;&#x25CF;&#x25CF;" Foreground="#5C6379" FontSize="13" Margin="8,0,0,0" VerticalAlignment="Center" IsHitTestVisible="False" Visibility="Collapsed"/></Grid>
          <TextBlock x:Name="lblSecret" Style="{StaticResource Uitleg}" Margin="0,4,0,0"/>
          <TextBlock Style="{StaticResource Lbl}" Text="Redirect URI"/><TextBox x:Name="txtRedirect"/>
         </StackPanel>
        </Border>
        <Border Style="{StaticResource Kaart}">
         <StackPanel>
          <TextBlock Style="{StaticResource KaartTitel}" Text="3. Aanmelden bij Exact"/>
          <TextBlock Style="{StaticResource Uitleg}" Text="Eenmalig (en opnieuw als de koppeling 30 dagen niet gebruikt werd). Meld aan met een Exact-gebruiker die toegang heeft tot alle administraties hieronder."/>
          <Border Background="#EEF0F7" CornerRadius="4" Padding="12,9" Margin="0,0,0,10"><TextBlock x:Name="lblExactStatus" TextWrapping="Wrap" Foreground="#1B2137"/></Border>
          <StackPanel Orientation="Horizontal"><Button x:Name="btnAanmelden" Style="{StaticResource Knop}"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE8A7;"/><TextBlock Text="a. Aanmeldpagina van Exact openen"/></StackPanel></Button></StackPanel>
          <TextBlock Style="{StaticResource Lbl}" Text="b. Na het aanmelden komt de browser op de Volvo-site. Plak hier de volledige adresregel (met ?code=...)"/>
          <TextBox x:Name="txtCode"/>
          <StackPanel Orientation="Horizontal" Margin="0,10,0,0"><Button x:Name="btnKoppel" Style="{StaticResource Primair}" Content="c. Koppelen"/></StackPanel>
         </StackPanel>
        </Border>
       </StackPanel>
       <StackPanel Grid.Column="2">
        <Border Style="{StaticResource Kaart}">
         <StackPanel>
          <TextBlock Style="{StaticResource KaartTitel}" Text="4. Dealers en Exact-administraties"/>
          <TextBlock Style="{StaticResource Uitleg}" Text="Elke dealer (het nummer in de bestandsnaam, bv. MUT_000123_...; met meerdere vestigingen onder één nummer ook het volgnummer, bv. 000092_02) boekt in zijn eigen Exact-administratie. De dealers worden automatisch ingevuld uit de bestanden op de GDS-share: kies per dealer de administratie in de keuzelijst en klik op 'Instellingen opslaan'. Moet een dealer niet naar Exact? Kies dan '— Niet verwerken —'."/>
          <Border x:Name="bnrDealerHint" Visibility="Collapsed" Background="#FBF3DD" BorderBrush="#DCB53F" BorderThickness="1" CornerRadius="6" Padding="10,8" Margin="0,0,0,10">
           <TextBlock x:Name="txtDealerHint" TextWrapping="Wrap" Foreground="#6B4E00"/></Border>
          <Border BorderBrush="#E2E5EE" BorderThickness="1" CornerRadius="4" Height="210">
           <DataGrid x:Name="dgDealers" AutoGenerateColumns="False" SelectionMode="Single" RowHeight="34" CanUserAddRows="False">
            <DataGrid.Columns>
             <DataGridTextColumn Header="Dealer" Binding="{Binding Dealer, UpdateSourceTrigger=PropertyChanged}" Width="Auto" MinWidth="90"/>
             <DataGridTemplateColumn Header="Exact-administratie" Width="*">
              <DataGridTemplateColumn.CellTemplate><DataTemplate>
               <ComboBox ItemsSource="{Binding Tag, RelativeSource={RelativeSource AncestorType=DataGrid}}" DisplayMemberPath="Tekst" SelectedValuePath="Code"
                         SelectedValue="{Binding Administratie, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" Margin="2,2,6,2" VerticalContentAlignment="Center"/>
              </DataTemplate></DataGridTemplateColumn.CellTemplate>
             </DataGridTemplateColumn>
            </DataGrid.Columns>
           </DataGrid>
          </Border>
          <WrapPanel Margin="0,8,0,-6"><!-- WrapPanel: in het Frans passen de 3 knoppen niet naast elkaar bij een smal venster -->
           <Button x:Name="btnAdmins" Style="{StaticResource Knop}" Content="Administraties ophalen uit Exact" Margin="0,0,8,6"/>
           <Button x:Name="btnDealerPlus" Style="{StaticResource Knop}" Content="+ Dealer" Margin="0,0,8,6"/>
           <Button x:Name="btnDealerMin" Style="{StaticResource Knop}" Content="Verwijderen" Margin="0,0,8,6"/>
          </WrapPanel>
          <TextBlock x:Name="lblAdmins" Style="{StaticResource Uitleg}" Margin="0,8,0,0"/>
         </StackPanel>
        </Border>
        <Border Style="{StaticResource Kaart}">
         <StackPanel>
          <TextBlock Style="{StaticResource KaartTitel}" Text="5. Btw"/>
          <TextBlock Style="{StaticResource Uitleg}" Text="Btw-code in Exact voor regels zonder btw in de GDS-bestanden (bv. afronding). Leeg = de eerste code van het type 'geen btw'."/>
          <TextBox x:Name="txtGeenBtw" Width="120" HorizontalAlignment="Left"/>
          <TextBlock x:Name="lblGeenBtw" Style="{StaticResource Uitleg}" Margin="0,4,0,0"/>
         </StackPanel>
        </Border>
        <Border Style="{StaticResource Kaart}">
         <StackPanel>
          <TextBlock Style="{StaticResource KaartTitel}" Text="6. Meldingen per mail (Outlook)"/>
          <TextBlock Style="{StaticResource Uitleg}" Text="Na een verwerking via dit programma. Verstuurd met het (klassieke) Outlook van de aangemelde Windows-gebruiker. Het nieuwe Outlook ondersteunt dit niet."/>
          <CheckBox x:Name="chkMailFout" Content="Mail sturen als er fouten zijn"/>
          <CheckBox x:Name="chkMailOk" Content="Ook mailen als alles gelukt is"/>
          <CheckBox x:Name="chkMailToon" Content="Mail eerst tonen in Outlook (niet automatisch versturen)"/>
          <TextBlock Style="{StaticResource Lbl}" Text="Aan (boekhouding/eindgebruikers, meerdere adressen met ; ertussen)"/><TextBox x:Name="txtMailAan"/>
          <TextBlock Style="{StaticResource Lbl}" Text="Kopie aan (IT Partner)"/><TextBox x:Name="txtMailCc"/>
          <StackPanel Orientation="Horizontal" Margin="0,10,0,0"><Button x:Name="btnTestmail" Style="{StaticResource Knop}" Content="Testmail"/></StackPanel>
         </StackPanel>
        </Border>
        <Border Style="{StaticResource Kaart}">
         <StackPanel>
          <TextBlock Style="{StaticResource KaartTitel}" Text="7. Taal"/>
          <TextBlock Style="{StaticResource Uitleg}" Text="Taal van het programma, de uitleg bij fouten en de mails. Het programma start opnieuw in de gekozen taal. De logboeken blijven in het Nederlands."/>
          <ComboBox x:Name="cmbTaal" Width="220" HorizontalAlignment="Left"/>
         </StackPanel>
        </Border>
        <Border Style="{StaticResource Kaart}">
         <StackPanel>
          <TextBlock Style="{StaticResource KaartTitel}" Text="8. Bestanden bewerken"/>
          <TextBlock Style="{StaticResource Uitleg}" Text="Laat de boekhouding fouten in een ACC- of MUT-bestand rechtstreeks aanpassen voor het naar Exact gaat (knop 'Bestand bewerken' op het tabblad Verwerken). Het originele bestand blijft bewaard in archief\bewerkt en elke wijziging komt met naam en tijdstip in logs\bewerkingen.log. Boekingen die na de aanpassing niet meer kloppen, worden niet bewaard."/>
          <CheckBox x:Name="chkBewerken" Content="Bestanden bewerken toelaten"/>
         </StackPanel>
        </Border>
       </StackPanel>
      </Grid>
     </ScrollViewer>
    </DockPanel>
   </TabItem>

   <!-- ============================================================ LOGBOEK -->
   <TabItem x:Name="tabLogboek" Header="Logboek">
    <Grid>
     <Grid.ColumnDefinitions><ColumnDefinition Width="Auto" MinWidth="300"/><ColumnDefinition Width="14"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
     <Border Style="{StaticResource Kaart}" Padding="0" Margin="0">
      <DockPanel>
       <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" Margin="10">
        <Button x:Name="btnLogsVernieuw" Style="{StaticResource Knop}" Content="Vernieuwen"/>
        <Button x:Name="btnLogsMap" Style="{StaticResource Knop}" Content="Map openen"/>
        <Button x:Name="btnRegister" Style="{StaticResource Knop}" Content="Register" ToolTip="archief\eol_geboekt.csv: alles wat al naar Exact ging"/>
       </StackPanel>
       <ListBox x:Name="lstLogs" BorderThickness="0" FontSize="13" Margin="4"/>
      </DockPanel>
     </Border>
     <Border Grid.Column="2" Style="{StaticResource Kaart}" Margin="0" Padding="0" Background="#1F2D6C" BorderBrush="#1F2D6C">
      <TextBox x:Name="txtLogInhoud" Background="Transparent" Foreground="#EEF0F7" BorderThickness="0" FontFamily="Consolas" FontSize="12" IsReadOnly="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Padding="12"><TextBox.Resources><Style TargetType="ScrollBar" BasedOn="{StaticResource {x:Type ScrollBar}}"><Setter Property="Foreground" Value="#8E9AD0"/></Style><SolidColorBrush x:Key="{x:Static SystemColors.ControlBrushKey}" Color="Transparent"/></TextBox.Resources></TextBox>
     </Border>
    </Grid>
   </TabItem>

  </TabControl>
 </DockPanel>
</Window>
'@

$DetailXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="1180" Height="720" Background="#F6F7FA" FontFamily="Segoe UI" WindowStartupLocation="CenterOwner" UseLayoutRounding="True">
 <Window.Resources><!--STIJL--></Window.Resources>
 <DockPanel>
  <Border DockPanel.Dock="Top" Background="#1F2D6C" Padding="20,12">
   <DockPanel>
    <Button x:Name="btnAfdruk" DockPanel.Dock="Right" Style="{StaticResource Knop}" Margin="16,0,0,0" VerticalAlignment="Center" Visibility="Collapsed" ToolTip="Volledige inhoud afdrukken (of als PDF bewaren via Microsoft Print to PDF)"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE749;"/><TextBlock Text="Afdrukken"/></StackPanel></Button>
    <Button x:Name="btnPdf" DockPanel.Dock="Right" Style="{StaticResource Knop}" Margin="16,0,0,0" VerticalAlignment="Center" Visibility="Collapsed" ToolTip="Volledige inhoud als PDF-bestand bewaren"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE8A5;"/><TextBlock Text="PDF"/></StackPanel></Button>
    <StackPanel><TextBlock x:Name="t1" Foreground="White" FontSize="17" FontWeight="SemiBold"/><TextBlock x:Name="t2" Foreground="#C9CFE6" FontSize="12" TextWrapping="Wrap"/></StackPanel>
   </DockPanel>
  </Border>
  <Border DockPanel.Dock="Top" Height="3" Background="#1F2D6C"/>
  <Grid Margin="16">
   <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition x:Name="rTussen" Height="10"/><RowDefinition x:Name="rOnder" Height="*"/></Grid.RowDefinitions>
   <Border Style="{StaticResource Kaart}" Padding="0" Margin="0"><DataGrid x:Name="g1" AutoGenerateColumns="True" IsReadOnly="True" SelectionMode="Single"/></Border>
   <GridSplitter Grid.Row="1" HorizontalAlignment="Stretch" Background="Transparent" ResizeDirection="Rows"/>
   <Border Grid.Row="2" x:Name="onder" Style="{StaticResource Kaart}" Padding="0" Margin="0">
    <Grid>
     <DataGrid x:Name="g2" AutoGenerateColumns="True" IsReadOnly="True"/>
     <TextBox x:Name="tx" Visibility="Collapsed" FontFamily="Consolas" FontSize="12" IsReadOnly="True" BorderThickness="0" Padding="10" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
    </Grid>
   </Border>
  </Grid>
 </DockPanel>
</Window>
'@

# Teksten in de XAML (Text, Content, Header, ToolTip, Title) vertalen voor het venster gebouwd wordt.
function Convert-XamlTaal([string]$xaml) {
  if ($script:Taal -eq 'nl') { return $xaml }
  [regex]::Replace($xaml, '(?<=\s(?:Text|Content|Header|ToolTip|Title)=")([^"{][^"]*)(?=")', { param($m) [Security.SecurityElement]::Escape((T ([Net.WebUtility]::HtmlDecode($m.Value)))) })
}
function New-Venster([string]$xaml) { [Windows.Markup.XamlReader]::Parse((Convert-XamlTaal $xaml).Replace('<!--STIJL-->', $Stijl)) }
$W = New-Venster $HoofdXaml
$C = @{}
foreach ($n in ([regex]::Matches($HoofdXaml, 'x:Name="(\w+)"') | ForEach-Object { $_.Groups[1].Value })) { $C[$n] = $W.FindName($n) }
$ico = Join-Path $Scripts 'eol.ico'
if (Test-Path $ico) { try { $W.Icon = [Windows.Media.Imaging.BitmapFrame]::Create((New-Object Uri $ico)) } catch {} }
# Logo: als vector (scherp op elke grootte); de PNG enkel als reserve
$logoXaml = Join-Path $Scripts 'itpartner_logo.xaml'; $logoPng = Join-Path $Scripts 'itpartner_logo.png'
try {
  if (Test-Path $logoXaml) { $W.FindName('logoHost').Content = [Windows.Markup.XamlReader]::Parse([IO.File]::ReadAllText($logoXaml)) }
  elseif (Test-Path $logoPng) {
    $bi = New-Object Windows.Media.Imaging.BitmapImage; $bi.BeginInit(); $bi.CacheOption = 'OnLoad'; $bi.DecodePixelHeight = 96; $bi.UriSource = New-Object Uri $logoPng; $bi.EndInit()
    $img = New-Object Windows.Controls.Image; $img.Source = $bi; [Windows.Media.RenderOptions]::SetBitmapScalingMode($img, 'HighQuality'); $W.FindName('logoHost').Content = $img
  }
} catch {}
$W.Title = "$(T 'Exact Online-koppeling') - $Klant"

# ================================================================= hulpfuncties
$Kwast = New-Object Windows.Media.BrushConverter
function Get-Kwast([string]$k) { $Kwast.ConvertFromString($k) }
$Groen = '#17683F'; $Rood = '#B3261E'; $Oranje = '#A33F06'; $Grijs = '#8188A0'; $Blauw = '#1F2D6C'
# Eigen dialoogvenster in de stijl van het programma (in plaats van de grijze Windows-melding).
#   -Kop: vette eerste regel; -Tekst: uitleg; -Lijst: rijen @(@('12345','Naam'), ...) in een kader; -Voetnoot: kleine tekst onderaan
#   -Soort: Information | Question | Warning | Error | Update; -Ja/-Nee: knopteksten (geen -Nee = enkel OK). Geeft $true bij -Ja.
$DialoogXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="540" SizeToContent="Height" WindowStyle="None" AllowsTransparency="True" Background="Transparent" ResizeMode="NoResize"
        FontFamily="Segoe UI" ShowInTaskbar="False" UseLayoutRounding="True">
 <Window.Resources><!--STIJL--></Window.Resources>
 <Border Margin="16" Background="White" CornerRadius="10" BorderBrush="#D5DAEA" BorderThickness="1">
  <Border.Effect><DropShadowEffect Color="#16204D" BlurRadius="24" ShadowDepth="4" Direction="270" Opacity="0.22"/></Border.Effect>
  <DockPanel>
   <Border x:Name="kop" DockPanel.Dock="Top" Background="#1F2D6C" CornerRadius="9,9,0,0" Padding="20,12">
    <DockPanel>
     <TextBlock x:Name="ico" FontFamily="Segoe MDL2 Assets" FontSize="16" Foreground="#DCB53F" VerticalAlignment="Center" Margin="0,0,12,0"/>
     <TextBlock x:Name="titel" Foreground="White" FontSize="14" FontWeight="SemiBold" VerticalAlignment="Center"/>
    </DockPanel>
   </Border>
   <Border x:Name="streep" DockPanel.Dock="Top" Height="3"><Border.Background><LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#1F2D6C" Offset="0"/><GradientStop Color="#DCB53F" Offset="1"/></LinearGradientBrush></Border.Background></Border>
   <Border DockPanel.Dock="Bottom" Background="#F6F7FA" CornerRadius="0,0,9,9" BorderBrush="#E2E5EE" BorderThickness="0,1,0,0" Padding="20,12">
    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
     <Button x:Name="nee" Style="{StaticResource Knop}" IsCancel="True" MinWidth="96"/>
     <Button x:Name="ja" Style="{StaticResource Primair}" Margin="0" MinWidth="110"/>
    </StackPanel>
   </Border>
   <StackPanel Margin="24,20,24,18">
    <TextBlock x:Name="hoofd" FontSize="16" FontWeight="SemiBold" Foreground="#1B2137" TextWrapping="Wrap" Margin="0,0,0,8"/>
    <TextBlock x:Name="tekst" FontSize="13" Foreground="#3A4160" TextWrapping="Wrap" LineHeight="19"/>
    <Border x:Name="lijstKader" Background="#F6F7FA" BorderBrush="#E2E5EE" BorderThickness="1" CornerRadius="6" Padding="14,8" Margin="0,12,0,0" Visibility="Collapsed">
     <ItemsControl x:Name="lijst"/>
    </Border>
    <TextBlock x:Name="voet" FontSize="12" Foreground="#5C6379" TextWrapping="Wrap" Margin="0,14,0,0" LineHeight="17" Visibility="Collapsed"/>
   </StackPanel>
  </DockPanel>
 </Border>
</Window>
'@
function Show-Dialoog {
  param([string]$Titel = 'Exact Online-koppeling', [string]$Kop, [string]$Tekst, $Lijst, [string]$Voetnoot,
        [string]$Soort = 'Information', [string]$Ja = 'OK', [string]$Nee, [switch]$GeenStandaard)
  # vaste teksten worden hier vertaald; teksten met gegevens erin vertaalt de aanroeper (T 'tekst {0}' $x)
  $Titel = T $Titel; $Kop = T $Kop; $Tekst = T $Tekst; $Voetnoot = T $Voetnoot; $Ja = T $Ja; if ($Nee) { $Nee = T $Nee }
  $d = New-Venster $DialoogXaml
  $g = @{}; foreach ($n in 'kop', 'ico', 'titel', 'hoofd', 'tekst', 'lijstKader', 'lijst', 'voet', 'ja', 'nee', 'streep') { $g[$n] = $d.FindName($n) }
  $stijl = @{ Information = @('#1F2D6C', [char]0xE946); Question = @('#1F2D6C', [char]0xE9CE); Warning = @('#8A4B08', [char]0xE7BA)
              Error = @('#9B1F18', [char]0xEA39); Update = @('#1F2D6C', [char]0xE896); Upload = @('#1F2D6C', [char]0xE898) }[$Soort]
  if (-not $stijl) { $stijl = @('#1F2D6C', [char]0xE946) }
  $g.kop.Background = Get-Kwast $stijl[0]; $g.ico.Text = "$($stijl[1])"; $g.titel.Text = $Titel
  if ($Kop) { $g.hoofd.Text = $Kop } else { $g.hoofd.Visibility = 'Collapsed' }
  if ($Tekst) { $g.tekst.Text = $Tekst } else { $g.tekst.Visibility = 'Collapsed' }
  if ($Lijst) {
    $g.lijstKader.Visibility = 'Visible'
    foreach ($r in @($Lijst)) {
      $rij = New-Object Windows.Controls.DockPanel; $rij.Margin = '0,3,0,3'
      $a = New-Object Windows.Controls.TextBlock; $a.Text = "$(@($r)[0])"; $a.Width = 70; $a.FontWeight = 'SemiBold'; $a.Foreground = Get-Kwast '#1F2D6C'; $a.FontSize = 13
      $b = New-Object Windows.Controls.TextBlock; $b.Text = "$(@($r)[1])"; $b.Foreground = Get-Kwast '#1B2137'; $b.FontSize = 13; $b.TextTrimming = 'CharacterEllipsis'
      [void]$rij.Children.Add($a); [void]$rij.Children.Add($b); [void]$g.lijst.Items.Add($rij)
    }
  }
  if ($Voetnoot) { $g.voet.Text = $Voetnoot; $g.voet.Visibility = 'Visible' }
  $g.ja.Content = $Ja
  if ($Nee) { $g.nee.Content = $Nee } else { $g.nee.Visibility = 'Collapsed'; $g.ja.IsCancel = $true }
  if (-not $GeenStandaard) { $g.ja.IsDefault = $true }
  if ($Soort -in 'Warning', 'Error') { $g.streep.Visibility = 'Collapsed' }
  if ($Soort -eq 'Error') { $g.ja.Background = Get-Kwast '#9B1F18'; $g.ja.BorderBrush = Get-Kwast '#9B1F18' }
  # Antwoord via een gedeeld object: in een GetNewClosure-blok wijst $script: naar een eigen bereik.
  $antw = @{ Ja = $false }
  $g.ja.Add_Click({ $antw.Ja = $true; $d.Close() }.GetNewClosure())
  $g.nee.Add_Click({ $d.Close() }.GetNewClosure())
  $g.kop.Add_MouseLeftButtonDown({ try { $d.DragMove() } catch {} }.GetNewClosure())
  if ($W -and $W.IsLoaded) { $d.Owner = $W; $d.WindowStartupLocation = 'CenterOwner' } else { $d.WindowStartupLocation = 'CenterScreen'; $d.Topmost = $true }
  $d.Add_ContentRendered({ if ($Nee -and $GeenStandaard) { [void]$g.nee.Focus() } else { [void]$g.ja.Focus() } }.GetNewClosure())
  if ($script:DlgSchermafdruk) {   # testmodus: dialoog als PNG bewaren in plaats van tonen
    $d.Owner = $null; $d.WindowStartupLocation = 'Manual'; $d.Left = -3000; $d.Top = 0; $d.ShowActivated = $false; $d.Show(); $d.UpdateLayout()
    $d.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
    $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap([int]$d.ActualWidth, [int]$d.ActualHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($d); $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $script:DlgNr++; $fs = [IO.File]::Create(($script:DlgSchermafdruk -f $script:DlgNr)); $enc.Save($fs); $fs.Close(); $d.Close(); return $true
  }
  if ($script:DlgKlik) {   # testmodus: echte klik op een knop nabootsen (Ja/Nee/Esc) en het antwoord teruggeven
    $wat = $script:DlgKlik; $d.Add_ContentRendered({
      if ($wat -eq 'Esc') { $d.Close() } else { $k = if ($wat -eq 'Ja') { $g.ja } else { $g.nee }; $k.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Button]::ClickEvent))) } }.GetNewClosure())
  }
  [void]$d.ShowDialog()
  $antw.Ja
}
function Show-Melding([string]$tekst, [string]$titel = 'Exact Online-koppeling', [string]$soort = 'Information') {
  $tekst = T $tekst
  # eerste alinea = kop, de rest = uitleg
  $delen = $tekst -split "`r?`n`r?`n", 2
  if ($delen.Count -eq 2 -and $delen[0].Length -le 120) { [void](Show-Dialoog -Titel $titel -Kop $delen[0] -Tekst $delen[1] -Soort $soort) }
  else { [void](Show-Dialoog -Titel $titel -Tekst $tekst -Soort $soort) }
}
function Confirm-Vraag([string]$tekst, [string]$titel = 'Bevestigen') {
  $tekst = T $tekst
  $delen = $tekst -split "`r?`n`r?`n", 2
  if ($delen.Count -eq 2 -and $delen[0].Length -le 160) { Show-Dialoog -Titel $titel -Kop $delen[0] -Tekst $delen[1] -Soort Question -Ja 'Ja' -Nee 'Nee' }
  else { Show-Dialoog -Titel $titel -Tekst $tekst -Soort Question -Ja 'Ja' -Nee 'Nee' }
}
function Invoke-Veilig([scriptblock]$sb) { try { & $sb } catch { Show-Melding "$(T 'Er liep iets mis:')`n`n$(T $_.Exception.Message)" 'Fout' 'Error' } }
function Set-Voet([string]$t) { $C.lblVoet.Text = $t }
function Add-Log([string]$t) { $v = if ($script:LogVak) { $C[$script:LogVak] } else { $C.txtLog }; $v.AppendText($t); $v.ScrollToEnd() }   # AIM-tabblad heeft een eigen verloop
function Format-Datum($d) { if ($d) { try { ([datetime]$d).ToString('dd-MM-yyyy HH:mm') } catch { "$d" } } else { '' } }

function Get-ExactKluis { if (Test-Path $Kluis) { try { Import-Clixml $Kluis } catch { $null } } else { $null } }
# Wat nog ontbreekt voor de GDS-share (veld op het scherm + naam). Share zonder gebruiker = lezen met de Windows-rechten (mag).
function Get-ShareOntbreekt {
  $cfg = $script:Cfg; $nieuw = -not $cfg.PbidatMap
  if ($nieuw) { [pscustomobject]@{ Veld = 'txtShare'; Naam = T 'de share' } }
  if (-not ($cfg.EolMap -or $cfg.PbidatMap)) { [pscustomobject]@{ Veld = 'txtEolMap'; Naam = T 'de map met de ACC/MUT-bestanden' } }
  if ($nieuw -and -not $cfg.PbidatGebruiker) { [pscustomobject]@{ Veld = 'txtShareGebr'; Naam = T 'de gebruiker' } }
  if (($nieuw -or $cfg.PbidatGebruiker) -and -not (Test-Path $ShareKluis)) { [pscustomobject]@{ Veld = 'pwdShare'; Naam = T 'het wachtwoord' } }
}
function Update-Status {
  $cfg = $script:Cfg
  # share
  if (-not $cfg.PbidatMap) {
    $C.dotShare.Fill = Get-Kwast $Oranje; $C.lblShare.Text = T 'GDS-share: niet ingesteld'; $C.lblShareKluis.Text = ''
  }
  elseif (-not $cfg.PbidatGebruiker) {
    $C.dotShare.Fill = Get-Kwast $(if ($script:ShareOk -eq $false) { $Rood } elseif ($script:ShareOk) { $Groen } else { $Grijs })
    $C.lblShare.Text = T 'GDS-map (zonder aparte gebruiker)'; $C.lblShareKluis.Text = T 'Geen gebruiker ingevuld: de map wordt gelezen met de rechten van de Windows-gebruiker.'
  }
  elseif (Test-Path $ShareKluis) {
    $u = ''; try { $u = (Import-Clixml $ShareKluis).UserName } catch {}
    if ($script:ShareOk -eq $true) { $C.dotShare.Fill = Get-Kwast $Groen; $C.lblShare.Text = T 'GDS-share verbonden' }
    elseif ($script:ShareOk -eq $false) { $C.dotShare.Fill = Get-Kwast $Rood; $C.lblShare.Text = T 'GDS-share: fout' }
    else { $C.dotShare.Fill = Get-Kwast $Grijs; $C.lblShare.Text = T 'GDS-share ingesteld' }
    $C.lblShareKluis.Text = T 'Wachtwoord bewaard voor {0} (Windows-gebruiker {1}). Leeg laten = niet wijzigen.' $u $env:USERNAME
  } else {
    $C.dotShare.Fill = Get-Kwast $Oranje; $C.lblShare.Text = T 'GDS-share: geen wachtwoord'
    $C.lblShareKluis.Text = T 'Nog geen wachtwoord bewaard voor Windows-gebruiker {0}.' $env:USERNAME
  }
  # hint + gele rand rond wat nog ingevuld moet worden
  $open = @(Get-ShareOntbreekt)
  $C.bnrShareHint.Visibility = if ($open.Count) { 'Visible' } else { 'Collapsed' }
  $C.txtShareHint.Text = if (-not $open.Count) { '' }
    elseif ($open.Count -eq 1 -and $open[0].Veld -eq 'pwdShare') { T "Share, map en gebruiker zijn al ingevuld. Enkel nog: het wachtwoord van {0} invullen en op 'Opslaan en verbinding testen' klikken. In Windows (Verkenner, netwerklocatie, stationsletter) hoeft niets ingesteld te worden." $cfg.PbidatGebruiker }
    else { T "Nog in te vullen: {0}. Deze gegevens krijg je van IT Partner. Klik daarna op 'Opslaan en verbinding testen'. In Windows (Verkenner, netwerklocatie, stationsletter) hoeft niets ingesteld te worden." (($open | ForEach-Object Naam) -join ', ') }
  foreach ($v in 'txtShare', 'txtEolMap', 'txtShareGebr', 'pwdShare') {
    $leeg = [bool]($open | Where-Object Veld -eq $v)
    $C[$v].BorderBrush = Get-Kwast $(if ($leeg) { '#DCB53F' } else { '#C9CFE6' })
    $C[$v].BorderThickness = if ($leeg) { '2' } else { '1' }
  }
  # exact
  $k = Get-ExactKluis
  Update-PwStippen
  $C.lblSecret.Text = if ($k -and $k.ClientSecret) { T 'Secret is bewaard (versleuteld). Leeg laten = niet wijzigen.' } else { T 'Nog geen secret bewaard.' }
  if ($k -and $k.RefreshToken) {
    $verniewd = $null; try { $verniewd = [datetime]$k.Vernieuwd } catch {}
    if ($verniewd -and $verniewd -lt (Get-Date).AddDays(-30)) {
      $C.dotExact.Fill = Get-Kwast $Rood; $C.lblExact.Text = T 'Exact: opnieuw aanmelden'
      $C.lblExactStatus.Text = T 'De koppeling is verlopen (laatst gebruikt {0}). Meld opnieuw aan (a, b, c).' (Format-Datum $verniewd)
    } else {
      $C.dotExact.Fill = Get-Kwast $Groen; $C.lblExact.Text = T 'Exact gekoppeld'
      $C.lblExactStatus.Text = $(if ($cfg.GuiExactGebruiker) { T 'Gekoppeld als {0} sinds {1}.' $cfg.GuiExactGebruiker (Format-Datum $k.Ingesteld) } else { T 'Gekoppeld sinds {0}.' (Format-Datum $k.Ingesteld) }) + ' ' +
        (T 'Laatst vernieuwd {0}; de koppeling blijft geldig zolang ze minstens om de 30 dagen gebruikt wordt.' (Format-Datum $verniewd))
    }
  } else {
    $C.dotExact.Fill = Get-Kwast $Oranje; $C.lblExact.Text = T 'Exact: niet gekoppeld'
    $C.lblExactStatus.Text = T 'Nog niet gekoppeld. Vul eerst de Exact-app in (2), dan a, b en c.'
  }
  $n = @(Get-DealerParen).Count
  $C.lblSub.Text = (@($(if ($cfg.Klant) { $cfg.Klant }), $(if ($n -eq 1) { T '1 dealer' } else { T '{0} dealers' $n }), $env:COMPUTERNAME) | Where-Object { $_ }) -join '  ·  '
  # welkom
  $ontbreekt = @()
  $shareOpen = @(Get-ShareOntbreekt)
  if (-not $cfg.PbidatMap) { $ontbreekt += T '1. de GDS-share' } elseif ($shareOpen.Count) { $ontbreekt += T '1. het share-wachtwoord' }
  if (-not $cfg.EolClientId) { $ontbreekt += T '2. de Exact-app' }
  if (-not ($k -and $k.RefreshToken)) { $ontbreekt += T '3. de aanmelding bij Exact' }
  $dlrOpen = @($script:Rijen | Where-Object { $_.Administratie -eq '-' -and $_.Dealer } | ForEach-Object Dealer | Sort-Object -Unique)
  if ($dlrOpen.Count) { $ontbreekt += T '4. de Exact-administratie voor dealer {0}' ($dlrOpen -join ', ') }
  elseif (-not $n -and -not @(Get-DealersOverslaan).Count) { $ontbreekt += T '4. de dealers en administraties' }
  if ($ontbreekt.Count) {
    $C.bnrWelkom.Visibility = 'Visible'
    $C.txtWelkom.Text = (T 'Nog in te stellen (tabblad Instellingen): {0}. Daarna kan je hier bestanden ophalen en naar Exact sturen.' ($ontbreekt -join ', ')) +
      $(if ($shareOpen.Count) { "`n" + (T 'Voor de GDS-share hoeft in Windows niets aangemaakt of gekoppeld te worden: het programma meldt zelf aan.') })
  }
  else { $C.bnrWelkom.Visibility = 'Collapsed' }
}

function Get-DealerParen {
  $cfg = $script:Cfg
  if ($cfg.EolDealers -is [hashtable] -and $cfg.EolDealers.Count) { foreach ($d in ($cfg.EolDealers.Keys | Sort-Object)) { [pscustomobject]@{ Dealer = "$d"; Divisie = "$($cfg.EolDealers[$d])" } } }
  elseif ($cfg.EolDivisie) { [pscustomobject]@{ Dealer = $(if ($cfg.EolDealer) { "$($cfg.EolDealer)" } else { '*' }); Divisie = "$($cfg.EolDivisie)" } }
}
# Dealers die bewust niet naar Exact gaan (keuze '— Niet verwerken —'), bewaard als '000121;000400'
function Get-DealersOverslaan { @("$($script:Cfg.EolDealersOverslaan)" -split '[;, ]+' | Where-Object { $_ }) }
function Get-AdminNaam([string]$code) { $n = $script:Cfg.GuiAdminNamen; if ($n -is [hashtable] -and $n.ContainsKey($code)) { $n[$code] } else { '' } }

# ================================================================= instellingen <-> scherm
$script:Dealers = New-Object 'Collections.ObjectModel.ObservableCollection[EolDealerRij]'
function Show-Instellingen {
  $cfg = $script:Cfg
  $C.txtShare.Text = "$($cfg.PbidatMap)"
  $C.txtEolMap.Text = if ($cfg.EolMap) { "$($cfg.EolMap)" } elseif ($cfg.PbidatMap) { Join-Path $cfg.PbidatMap 'EOL' } else { '' }
  $C.txtShareGebr.Text = "$($cfg.PbidatGebruiker)"
  $C.txtEolUrl.Text = if ($cfg.EolUrl) { "$($cfg.EolUrl)" } else { 'https://start.exactonline.be' }
  $C.txtClientId.Text = "$($cfg.EolClientId)"
  $C.txtRedirect.Text = if ($cfg.EolRedirectUri) { "$($cfg.EolRedirectUri)" } else { 'https://www.volvocars.com/be' }
  if ($cfg.EolGeenBtwCode -is [hashtable]) {
    $C.txtGeenBtw.Text = ''; $C.txtGeenBtw.IsEnabled = $false
    $C.lblGeenBtw.Text = T 'Per dealer ingesteld in klant.psd1: {0}' (($cfg.EolGeenBtwCode.GetEnumerator() | ForEach-Object { "$($_.Name)='$($_.Value)'" }) -join ', ')
  } else { $C.txtGeenBtw.Text = "$($cfg.EolGeenBtwCode)"; $C.lblGeenBtw.Text = '' }
  $C.chkMailFout.IsChecked = [bool]$cfg.GuiMailFout
  $C.chkMailOk.IsChecked = [bool]$cfg.GuiMailOk
  $C.chkMailToon.IsChecked = if ($null -eq $cfg.GuiMailToon) { $true } else { [bool]$cfg.GuiMailToon }
  $C.chkBewerken.IsChecked = [bool]$cfg.GuiBewerken
  $C.btnBewerk.Visibility = if ($cfg.GuiBewerken) { 'Visible' } else { 'Collapsed' }   # enkel zichtbaar als het bewaard aanstaat
  $C.txtMailAan.Text = "$($cfg.GuiMailAan)"
  $C.txtMailCc.Text = if ($null -ne $cfg.GuiMailCc) { "$($cfg.GuiMailCc)" } else { 'support@itpartner.be' }
  $paren = @(Get-DealerParen)
  Update-AdminKeuze @($paren | ForEach-Object { "$($_.Divisie)" })
  $script:Dealers.Clear()
  foreach ($p in $paren) { $r = New-Object EolDealerRij; $r.Dealer = $p.Dealer; $r.Administratie = "$($p.Divisie)"; $r.Naam = Get-AdminNaam $p.Divisie; $script:Dealers.Add($r) }
  foreach ($d in (Get-DealersOverslaan)) { if (-not ($paren | Where-Object Dealer -eq $d)) { $r = New-Object EolDealerRij; $r.Dealer = $d; $r.Administratie = '-'; $r.Naam = ''; $script:Dealers.Add($r) } }
  $C.dgDealers.ItemsSource = $script:Dealers
  Add-DealersUitBestanden
}
# Keuzelijst met administraties (uit Exact, bewaard in GuiAdminNamen). Nooit leegmaken: een ComboBox met een gebonden
# SelectedValue zet de waarde anders op leeg. Enkel toevoegen / tekst bijwerken.
$script:Dealers.add_CollectionChanged({ param($s, $e) foreach ($r in @($e.NewItems)) { if ($r) { $r.add_PropertyChanged({ Update-DealerHint }) } }; Update-DealerHint })
$script:AdminKeuze = New-Object 'Collections.ObjectModel.ObservableCollection[EolAdmin]'
$C.dgDealers.Tag = $script:AdminKeuze
function Update-AdminKeuze([string[]]$extra) {
  $namen = $script:Cfg.GuiAdminNamen; if (-not ($namen -is [hashtable])) { $namen = @{} }
  # vaste eerste keuze: deze dealer niet naar Exact sturen
  $niet = $script:AdminKeuze | Where-Object Code -eq '-' | Select-Object -First 1
  if (-not $niet) { $niet = New-Object EolAdmin; $niet.Code = '-'; $niet.Tekst = T '— Niet verwerken —'; $script:AdminKeuze.Insert(0, $niet) }
  $codes = @($namen.Keys | Sort-Object { $namen[$_] }) + @($extra | Where-Object { $_ -and $_ -ne '0' -and $_ -ne '-' })
  foreach ($code in $codes) {
    $tekst = if ($namen[$code]) { "$code   $($namen[$code])" } else { "$code" }
    $a = $script:AdminKeuze | Where-Object Code -eq $code | Select-Object -First 1
    if ($a) { $a.Tekst = $tekst } else { $a = New-Object EolAdmin; $a.Code = $code; $a.Tekst = $tekst; $script:AdminKeuze.Add($a) }
  }
  $C.lblAdmins.Text = if ($namen.Count) { (T '{0} administratie(s) in de keuzelijst' $namen.Count) + $(if ($script:Cfg.GuiExactGebruiker) { ' (' + (T 'Exact-gebruiker {0}' $script:Cfg.GuiExactGebruiker) + ')' }) + '. ' + (T "Ontbreekt er een? Klik op 'Administraties ophalen uit Exact'.") }
    else { T "De keuzelijst is nog leeg: meld eerst aan bij Exact (3) en klik dan op 'Administraties ophalen uit Exact'." }
}
# Dealers uit de opgehaalde bestanden die nog niet in de tabel staan: rij toevoegen met lege administratie
function Add-DealersUitBestanden {
  $nieuw = @($script:Rijen | ForEach-Object { "$($_.Dealer)".Trim() } | Where-Object { $_ } | Sort-Object -Unique |
    Where-Object { $d = $_; -not ($script:Dealers | Where-Object { "$($_.Dealer)".Trim() -eq $d }) })
  foreach ($d in $nieuw) { $r = New-Object EolDealerRij; $r.Dealer = $d; $r.Administratie = ''; $script:Dealers.Add($r) }
  # Dealernummer met meerdere vestigingen (bestanden als 000092_02, 000092_03): de oude rij met enkel het nummer
  # vangt niets meer op (elke vestiging is een eigen dealer) -> automatisch weghalen en meteen opslaan.
  $inBestanden = @($script:Rijen | ForEach-Object { "$($_.Dealer)".Trim() } | Sort-Object -Unique)
  $oud = @($script:Dealers | Where-Object { $n = "$($_.Dealer)".Trim(); $n -match '^\d+$' -and $inBestanden -notcontains $n -and @($inBestanden | Where-Object { $_ -like "$($n)_*" }).Count })
  if ($oud.Count) {
    $script:VestigingMelding = @($oud | ForEach-Object { "$($_.Dealer)".Trim() })
    foreach ($r in $oud) { [void]$script:Dealers.Remove($r) }
    try { Save-Instellingen -Stil } catch {}
  }
  Update-DealerHint
}
function Update-DealerHint {
  $open = @($script:Dealers | Where-Object { "$($_.Dealer)".Trim() -and -not "$($_.Administratie)".Trim() } | ForEach-Object { "$($_.Dealer)".Trim() })
  $zonder = @($script:Dealers | Where-Object { "$($_.Administratie)".Trim() -and "$($_.Administratie)".Trim() -ne '-' -and -not "$($_.Dealer)".Trim() })
  $t = @()
  foreach ($v in @($script:VestigingMelding)) { if ($v) { $t += T 'Dealer {0} heeft meerdere vestigingen ({0}_02, {0}_03 ...): elke vestiging heeft nu een eigen rij en de rij {0} is weggehaald.' $v } }
  if ($open.Count) { $t += T "Kies nog de Exact-administratie voor dealer {0} en klik op 'Instellingen opslaan'." ($open -join ', ') }
  if ($zonder.Count) { $t += T 'Er staat een administratie zonder dealernummer: vul het dealernummer in (uit de bestandsnaam) of verwijder die rij.' }
  if (-not $script:Dealers.Count) { $t += T "Nog geen dealers: klik op het tabblad Verwerken op 'Bestanden ophalen', dan verschijnen de dealers uit de bestanden hier vanzelf." }
  $C.bnrDealerHint.Visibility = if ($t.Count) { 'Visible' } else { 'Collapsed' }
  $C.txtDealerHint.Text = $t -join "`n"
}
function Save-Instellingen([switch]$Stil) {
  $C.dgDealers.CommitEdit(); $C.dgDealers.CommitEdit()
  $h = @{}
  if (Test-Path $InstBestand) { $o = Import-PowerShellDataFile $InstBestand; foreach ($k in $o.Keys) { $h[$k] = $o[$k] } }
  $share = $C.txtShare.Text.Trim().TrimEnd('\'); $map = $C.txtEolMap.Text.Trim().TrimEnd('\')
  $h.PbidatMap = $share; $h.EolMap = $map; $h.PbidatGebruiker = $C.txtShareGebr.Text.Trim()
  # wat na het aanmelden nagekeken wordt: de map zelf (relatief t.o.v. de share)
  if ($share -and $map -and $map.StartsWith("$share\", [StringComparison]::OrdinalIgnoreCase)) { $h.ShareControle = $map.Substring($share.Length + 1) }
  elseif ($share -and $map -eq $share) { $h.ShareControle = '' }
  $h.EolUrl = $C.txtEolUrl.Text.Trim().TrimEnd('/'); $h.EolClientId = $C.txtClientId.Text.Trim(); $h.EolRedirectUri = $C.txtRedirect.Text.Trim()
  if ($C.txtGeenBtw.IsEnabled) { $h.EolGeenBtwCode = $C.txtGeenBtw.Text.Trim() }
  # dealer zonder administratie = nog niet ingesteld (wordt niet bewaard, komt terug bij het ophalen van de bestanden);
  # administratie zonder dealer = fout, anders verdwijnt die stilletjes
  $zonder = @($script:Dealers | Where-Object { "$($_.Administratie)".Trim() -and "$($_.Administratie)".Trim() -ne '-' -and -not "$($_.Dealer)".Trim() })
  if ($zonder.Count) { throw ((T 'Administratie {0} staat er zonder dealernummer.' (($zonder | ForEach-Object { "$($_.Administratie)".Trim() }) -join ', ')) + "`n`n" + (T 'Vul in de kolom Dealer het dealernummer in (het nummer in de bestandsnaam, bv. MUT_000123_...; met meerdere vestigingen onder één nummer ook het volgnummer, bv. 000092_02) of verwijder die rij.')) }
  $h.EolDealersOverslaan = (@($script:Dealers | Where-Object { "$($_.Dealer)".Trim() -and "$($_.Administratie)".Trim() -eq '-' } | ForEach-Object { "$($_.Dealer)".Trim() } | Sort-Object -Unique) -join ';')
  $paren = @($script:Dealers | Where-Object { "$($_.Dealer)".Trim() -and "$($_.Administratie)".Trim() -and "$($_.Administratie)".Trim() -ne '-' })
  foreach ($p in $paren) { if ("$($p.Administratie)".Trim() -notmatch '^\d+$') { throw (T "Dealer {0}: administratie '{1}' is geen nummer." $p.Dealer $p.Administratie) } }
  if ($paren.Count -eq 1) { $h.EolDealers = @{}; $h.EolDealer = "$($paren[0].Dealer)".Trim(); $h.EolDivisie = [int]"$($paren[0].Administratie)".Trim() }
  else { $d = @{}; foreach ($p in $paren) { $d["$($p.Dealer)".Trim()] = [int]"$($p.Administratie)".Trim() }; $h.EolDealers = $d; $h.EolDealer = ''; $h.EolDivisie = 0 }
  $h.GuiMailFout = [bool]$C.chkMailFout.IsChecked; $h.GuiMailOk = [bool]$C.chkMailOk.IsChecked; $h.GuiMailToon = [bool]$C.chkMailToon.IsChecked
  $h.GuiMailAan = $C.txtMailAan.Text.Trim(); $h.GuiMailCc = $C.txtMailCc.Text.Trim()
  $h.GuiBewerken = [bool]$C.chkBewerken.IsChecked
  $C.btnBewerk.Visibility = if ($h.GuiBewerken) { 'Visible' } else { 'Collapsed' }
  if (-not $h.ContainsKey('GuiAdminNamen')) { $h.GuiAdminNamen = @{} }
  Save-InstellingenBestand $h
  # geheimen (enkel als er iets ingevuld is)
  if ($C.pwdSecret.SecurePassword.Length) {
    $k = Get-ExactKluis
    if (-not $k) { $k = [pscustomobject]@{ ClientSecret = $null; RefreshToken = $null; AccessToken = $null; Verloopt = 0; Vernieuwd = ''; Ingesteld = ''; Door = "$env:USERDOMAIN\$env:USERNAME" } }
    $k.ClientSecret = $C.pwdSecret.SecurePassword.Copy()
    New-Item -ItemType Directory -Force (Split-Path $Kluis) | Out-Null; $k | Export-Clixml $Kluis
    $C.pwdSecret.Clear()
  }
  if ($C.pwdShare.SecurePassword.Length) {
    if (-not $h.PbidatGebruiker) { throw (T 'Vul de gebruiker voor de share in.') }
    New-Item -ItemType Directory -Force (Split-Path $ShareKluis) | Out-Null
    (New-Object Management.Automation.PSCredential($h.PbidatGebruiker, $C.pwdShare.SecurePassword.Copy())) | Export-Clixml $ShareKluis
    $C.pwdShare.Clear(); $script:ShareOk = $null; Set-SharePwZicht $false
  }
  Update-Status
  if (-not $Stil) { $C.lblBewaard.Text = T 'Opgeslagen om {0}' $((Get-Date).ToString('HH:mm:ss')) }
}

# ================================================================= eol_koppeling.ps1 op de achtergrond
$script:Proc = $null
$script:Timer = New-Object Windows.Threading.DispatcherTimer
$script:Timer.Interval = [TimeSpan]::FromMilliseconds(300)
function Read-Nieuw {
  $uit = ''
  try {
    $fs = New-Object IO.FileStream($script:UitBestand, 'Open', 'Read', 'ReadWrite')
    try {
      if ($fs.Length -gt $script:Gelezen) {
        $null = $fs.Seek($script:Gelezen, 'Begin'); $buf = New-Object byte[] ($fs.Length - $script:Gelezen)
        $n = $fs.Read($buf, 0, $buf.Length); $script:Gelezen += $n
        $uit = [Text.Encoding]::UTF8.GetString($buf, 0, $n)
      }
    } finally { $fs.Close() }
  } catch {}
  $uit
}
function Push-Tekst([string]$t, [switch]$Einde) {
  if ($t) { [void]$script:Buffer.Append($t); $script:Rest += $t }
  $regels = $script:Rest -split "`r?`n"
  $script:Rest = if ($Einde) { '' } else { $regels[-1] }
  $af = if ($Einde) { $regels } else { $regels[0..($regels.Count - 2)] }
  if ($regels.Count -le 1 -and -not $Einde) { return }
  $stap = @($af | Where-Object { $_ -match '^##STAP##' }); if ($stap.Count) { Update-Voortgang $stap[-1].Substring(8) }
  $toon = @($af | Where-Object { $_ -notmatch '^##(JSON|STAP)##' -and $_ -notmatch '^\*{10}|^Transcript|^Windows PowerShell transcript' })
  if ($toon.Count) { Add-Log ((@($toon | ForEach-Object { Convert-EolTekst $_ }) -join "`r`n") + "`r`n") }   # scherm in de taal van het programma; het logbestand blijft Nederlands
}
$script:Timer.Add_Tick({
  try {
    Update-Klok
    Push-Tekst (Read-Nieuw)
    if ($script:Proc -and $script:Proc.HasExited) {
      $script:Timer.Stop(); Start-Sleep -Milliseconds 150
      Push-Tekst (Read-Nieuw) -Einde
      $err = ''; if (Test-Path $script:ErrBestand) { $err = (Get-Content $script:ErrBestand -Raw -Encoding UTF8) }
      if ($err) { $err = ($err -split "`r?`n" | Where-Object { $_ -and $_ -notmatch '^\s*(\+|At line|At .*\.ps1|CategoryInfo|FullyQualifiedErrorId|~)' }) -join "`r`n" }
      if ($err) { Add-Log "$err`r`n" }
      $code = $script:Proc.ExitCode; $script:Proc = $null
      $script:LaatsteDuur = $script:RunSw.Elapsed.TotalSeconds; $script:RunSw.Stop(); $C.pnlVoortgang.Visibility = 'Collapsed'
      Set-Bezig $false
      $json = @(($script:Buffer.ToString() -split "`r?`n") | Where-Object { $_ -match '^##JSON##' } | ForEach-Object { $_.Substring(8) | ConvertFrom-Json })
      $klaar = $script:Klaar
      & $klaar $json $code $err
    }
  } catch { $script:Timer.Stop(); Set-Bezig $false; Show-Melding (T 'Fout bij het opvolgen: {0}' $_.Exception.Message) 'Fout' 'Error' }
})
# ---- voortgang en duur
$script:RunSw = New-Object Diagnostics.Stopwatch; $script:VgBestanden = @(); $script:VgFrac = 0.0; $script:BezigWat = ''; $script:LaatsteDuur = $null
function Format-Duur([double]$s) {   # 42 s / 3 min 12 s / 1 u 05 min
  $t = [TimeSpan]::FromSeconds([math]::Round($s))
  if ($t.TotalHours -ge 1) { T '{0} u {1:00} min' ([int][math]::Floor($t.TotalHours)) $t.Minutes } elseif ($t.TotalMinutes -ge 1) { '{0} min {1} s' -f [int][math]::Floor($t.TotalMinutes), $t.Seconds } else { "$($t.Seconds) s" }
}
function Update-Klok {
  if (-not $script:RunSw.IsRunning) { return }
  $e = $script:RunSw.Elapsed; $k = if ($e.TotalHours -ge 1) { '{0}:{1:00}:{2:00}' -f [int][math]::Floor($e.TotalHours), $e.Minutes, $e.Seconds } else { '{0}:{1:00}' -f [int][math]::Floor($e.TotalMinutes), $e.Seconds }
  $C.txtKlok.Text = $k; Set-Voet "$(T 'Bezig: {0} ...' $script:BezigWat)  $k"
  $C.barVoortgang.Width = [math]::Max(0.0, $C.trkVoortgang.ActualWidth * [math]::Min(1.0, [double]$script:VgFrac))
}
function Update-Voortgang([string]$regel) {   # dealer|bestand|nr|totaal|tekst (van eol_koppeling.ps1 -Gui)
  $d = $regel -split '\|', 5; if ($d.Count -lt 5) { return }
  $dealer = $d[0]; $bestand = $d[1]; $nr = [int]$d[2]; $tot = [int]$d[3]; $wat = T $d[4]   # 'klant', 'boeking', 'Gegevens ophalen uit Exact'
  $sKlaar = T 'Klaar'; $sBezig = T 'Bezig ...'
  $n = [math]::Max(1, $script:VgBestanden.Count)
  if ($bestand) {
    $i = [array]::IndexOf([string[]]$script:VgBestanden, $bestand); if ($i -lt 0) { $i = 0 }
    # gewogen naar grootte (kB): een bestand met 300 boekingen telt zwaarder dan een met 3
    $gw = @($script:VgGewicht); if ($gw.Count -ne $script:VgBestanden.Count) { $gw = @(1) * $n }
    $som = 0.0; foreach ($x in $gw) { $som += $x }; $voor = 0.0; for ($j = 0; $j -lt $i; $j++) { $voor += $gw[$j] }
    $script:VgFrac = ($voor + $gw[$i] * $(if ($tot) { $nr / $tot } else { 0 })) / [math]::Max(1.0, $som)
    $C.txtStap.Text = $bestand
    $C.txtDetail.Text = "$([int][math]::Round($script:VgFrac * 100)) %  ·  $(T 'bestand {0} van {1}' ($i + 1) $n)  ·  $(if ($tot) { T '{0} {1} van {2}' $wat $nr $tot } else { T 'lezen' })$(if ($dealer) { "  ·  dealer $dealer" })"
    foreach ($r in $script:Rijen) { $j = [array]::IndexOf([string[]]$script:VgBestanden, $r.Bestand); if ($j -lt 0) { continue }
      if ($j -lt $i) { if ($r.Status -ne $sKlaar) { $r.Status = $sKlaar; $r.StatusKleur = $Grijs } } elseif ($j -eq $i) { if ($r.Status -ne $sBezig) { $r.Status = $sBezig; $r.StatusKleur = $Blauw } } }
  } else {
    $C.txtStap.Text = "Dealer $dealer  ·  $wat"
    $C.txtDetail.Text = "$([int][math]::Round($script:VgFrac * 100)) %  ·  $(T '{0} bestand(en)' $n)"
  }
  Update-Klok
}
function Start-Eol([string]$argumenten, [scriptblock]$klaar, [string]$wat, [switch]$LogLeeg, [string[]]$Voortgang, [string]$LogVak = 'txtLog') {
  if ($script:Proc) { Show-Melding 'Er loopt al een verwerking. Wacht tot ze klaar is.'; return }
  $script:LogVak = $LogVak
  $wat = T $wat
  $script:UitBestand = Join-Path $env:TEMP "eol_gui_$PID.out"; $script:ErrBestand = Join-Path $env:TEMP "eol_gui_$PID.err"
  Remove-Item $script:UitBestand, $script:ErrBestand -Force -ErrorAction SilentlyContinue
  $script:Gelezen = 0; $script:Rest = ''; $script:Buffer = New-Object Text.StringBuilder; $script:Klaar = $klaar
  if ($LogLeeg) { $C[$LogVak].Clear() }
  Add-Log "---- $((Get-Date).ToString('HH:mm:ss'))  $wat`r`n"
  $a = "-NoProfile -ExecutionPolicy Bypass -File `"$Koppeling`" $argumenten"
  $script:Proc = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList $a -WorkingDirectory $Scripts -WindowStyle Hidden `
    -RedirectStandardOutput $script:UitBestand -RedirectStandardError $script:ErrBestand -PassThru
  $null = $script:Proc.Handle   # anders is ExitCode leeg
  $script:BezigWat = $wat; $script:RunSw.Restart(); $script:VgFrac = 0.0; $script:VgBestanden = @($Voortgang)
  $script:VgGewicht = @(foreach ($b in $script:VgBestanden) { $r = @($script:Rijen | Where-Object { $_.Bestand -eq $b })[0]; $g = 1.0; if ($r -and $r.Kb) { [void][double]::TryParse(($r.Kb -replace '[^\d]', ''), [ref]$g) }; [math]::Max(1.0, $g) })
  if ($Voortgang) { $C.txtStap.Text = T 'Starten ...'; $C.txtDetail.Text = T '{0} bestand(en)' $Voortgang.Count; $C.txtKlok.Text = '0:00'; $C.barVoortgang.Width = 0
    $C.txtResultaatSub.Visibility = 'Collapsed'; $C.pnlVoortgang.Visibility = 'Visible' }
  Set-Bezig $true $wat
  $script:Timer.Start()
}
function Set-Bezig([bool]$b, [string]$wat) {
  foreach ($n in 'btnOphalen', 'btnProef', 'btnUpload', 'btnBekijk', 'btnBewerk', 'btnShareTest', 'btnKoppel', 'btnAdmins', 'btnBewaar', 'btnAimMaak', 'btnAimJaren', 'btnKredietProef', 'btnKredietStuur') { $C[$n].IsEnabled = -not $b }
  $C.btnStop.Visibility = if ($b) { 'Visible' } else { 'Collapsed' }
  $W.Cursor = if ($b) { [Windows.Input.Cursors]::AppStarting } else { $null }
  Set-Voet $(if ($b) { T 'Bezig: {0} ...' $wat } else { T 'Klaar.' })
}
function Quote([string]$s) { '"' + $s.Replace('"', '') + '"' }

# ================================================================= bestanden
$script:Rijen = New-Object 'Collections.ObjectModel.ObservableCollection[EolRij]'
$C.dgBestanden.ItemsSource = $script:Rijen
$script:LaatsteStatus = @{}
function Update-Teller {
  $k = @($script:Rijen | Where-Object { $_.Kies })
  $a = @($k | Where-Object { $_.Soort -eq 'ACC' }).Count; $m = @($k | Where-Object { $_.Soort -eq 'MUT' }).Count
  $C.lblTeller.Text = if ($k.Count) { T '{0} aangevinkt ({1} ACC, {2} MUT)' $k.Count $a $m } else { T '{0} bestand(en)' $script:Rijen.Count }
}
function Get-Bestanden {
  Start-Eol '-Lijst' {
    param($json, $code, $err)
    $j = $json | Where-Object { $_.PSObject.Properties['Bestanden'] -or $_.PSObject.Properties['Fout'] } | Select-Object -Last 1
    if (-not $j -or $j.Fout) {
      $script:ShareOk = $false; Update-Status
      $m = if ($j.Fout) { "$(Convert-EolTekst $j.Fout)`n`n$(T 'Wat te doen:') $($j.Uitleg)" } else { "$(T 'Geen antwoord van eol_koppeling.ps1.')`n$err" }
      if (Show-Dialoog -Titel 'GDS-share' -Soort Warning -Kop 'Bestanden ophalen mislukt.' -Tekst $m -Ja 'Naar instellingen' -Nee 'Sluiten') { Show-ShareInstelling }
      return
    }
    $script:ShareOk = $true; Update-Status
    $script:Rijen.Clear()
    # bestanden van dealers op '— Niet verwerken —' niet tonen (enkel geteld, vermeld onderaan)
    $verborgen = @($j.Bestanden | Where-Object { $_.Overslaan -and -not $_.Administratie }).Count
    foreach ($b in @($j.Bestanden | Where-Object { -not ($_.Overslaan -and -not $_.Administratie) })) {
      $r = New-Object EolRij
      $r.Soort = $b.Soort; $r.SoortKleur = if ($b.Soort -eq 'ACC') { '#1F2D6C' } else { '#A9822A' }
      $r.Dealer = $b.Dealer; $r.Bestand = $b.Bestand; $r.Kb = "$($b.Kb)"
      $r.Datum = try { [datetime]::ParseExact($b.Datum, 'yyyy-MM-dd HH:mm', $null).ToString('dd-MM-yyyy HH:mm') } catch { $b.Datum }
      $r.Aantal = if ($null -ne $b.Aantal) { if ($b.Soort -eq 'ACC') { T '{0} klant(en)' $b.Aantal } else { T '{0} boeking(en)' $b.Aantal } } else { '?' }
      if ($b.Administratie) { $nm = Get-AdminNaam "$($b.Administratie)"; $r.Administratie = "$($b.Administratie)$(if ($nm) { "  ·  $nm" })" }
      elseif ($b.Overslaan) { $r.Administratie = T '— Niet verwerken —' } else { $r.Administratie = '-' }
      $r.Kiesbaar = $true; $r.Status = T 'Klaar om te verwerken'; $r.StatusKleur = '#5C6379'
      if ($b.Overslaan -and -not $b.Administratie) { $r.Kiesbaar = $false; $r.Status = T 'Niet verwerken (ingesteld)'; $r.StatusKleur = '#8A90A6' }
      elseif (-not $b.Administratie) { $r.Kiesbaar = $false; $r.Status = T 'Dealer niet ingesteld'; $r.StatusKleur = $Oranje }
      elseif ($b.Fout) { $r.Kiesbaar = $false; $r.Status = T 'Onleesbaar: {0}' $b.Fout; $r.StatusKleur = $Rood }
      elseif ($b.TeRecent) { $r.Kiesbaar = $false; $r.Status = T 'Nog aan het binnenkomen (< 2 min)'; $r.StatusKleur = $Oranje }
      if ($r.Kiesbaar -and $script:LaatsteStatus.ContainsKey($b.Bestand)) { $s = $script:LaatsteStatus[$b.Bestand]; $r.Status = $s[0]; $r.StatusKleur = $s[1] }
      $r.add_PropertyChanged({ Update-Teller })
      $script:Rijen.Add($r)
    }
    $C.lblLeeg.Visibility = if ($script:Rijen.Count) { 'Collapsed' } else { 'Visible' }
    if (-not $script:Rijen.Count) { $C.lblLeeg.Text = (T 'Geen ACC- of MUT-bestanden in {0}. Alles is verwerkt.' $j.Map) + $(if ($verborgen) { ' ' + (T '{0} bestand(en) van dealers op Niet verwerken worden niet getoond.' $verborgen) }) }
    Update-Teller
    Add-DealersUitBestanden; Update-Status
    Set-Voet ($(if ($verborgen) { (T '{0} verborgen (Niet verwerken)' $verborgen) + '  ·  ' }) + (T '{0} bestand(en) in {1} - opgehaald om {2}' $script:Rijen.Count $j.Map $((Get-Date).ToString('HH:mm'))))
  } 'Bestanden ophalen van de GDS-share'
}

function Start-Verwerking([switch]$Proef) {
  $k = @($script:Rijen | Where-Object { $_.Kies })
  if (-not $k.Count) { Show-Melding 'Vink eerst de bestanden aan die je wil verwerken.'; return }
  # MUT zonder bijhorende ACC: klanten kunnen ontbreken
  $accOpen = @($script:Rijen | Where-Object { $_.Soort -eq 'ACC' -and $_.Kiesbaar -and -not $_.Kies })
  $mutDealers = @($k | Where-Object { $_.Soort -eq 'MUT' } | ForEach-Object Dealer | Select-Object -Unique)
  $risico = @($accOpen | Where-Object { $mutDealers -contains $_.Dealer })
  if ($risico.Count) {
    $lijst = @($risico | Select-Object -First 6 | ForEach-Object { , @("$($_.Dealer)", "$($_.Bestand)") })
    $ok = Show-Dialoog -Titel 'Klantbestanden niet geselecteerd' -Soort Warning `
      -Kop $(if ($risico.Count -eq 1) { T '1 klantbestand is niet geselecteerd' } else { T '{0} klantbestanden zijn niet geselecteerd' $risico.Count }) `
      -Tekst "Je verwerkt boekingen zonder de klantbestanden van dezelfde dealer. Klanten die nieuw zijn in die bestanden, bestaan dan nog niet in Exact Online. Boekingen voor die klanten worden geweigerd." `
      -Lijst $lijst -Voetnoot 'Aanbevolen: selecteer de klantbestanden ook. Klanten worden altijd eerst verwerkt, daarna de boekingen.' `
      -Ja 'Toch verwerken' -Nee 'Annuleren' -GeenStandaard
    if (-not $ok) { return }
  }
  $a = @($k | Where-Object { $_.Soort -eq 'ACC' }).Count; $m = $k.Count - $a
  if (-not $Proef) {
    $adm = @($k | ForEach-Object { "$($_.Administratie)" } | Select-Object -Unique | ForEach-Object {
      $code = ($_ -split '\s+', 2)[0]; $naam = Get-AdminNaam $code; if (-not $naam -and $_ -match '^\S+\s+(.+)$') { $naam = $Matches[1] }
      , @($code, $naam) })
    $delen = @(); if ($a) { $delen += $(if ($a -eq 1) { T '1 klantbestand' } else { T '{0} klantbestanden' $a }) }; if ($m) { $delen += $(if ($m -eq 1) { T '1 boekingsbestand' } else { T '{0} boekingsbestanden' $m }) }
    $ok = Show-Dialoog -Titel 'Naar Exact Online sturen' -Soort Upload -Kop (T '{0} verwerken' ($delen -join (T ' en '))) `
      -Tekst $(if ($adm.Count -eq 1) { T 'De gegevens worden doorgestuurd naar deze administratie in Exact Online:' } else { T 'De gegevens worden doorgestuurd naar deze {0} administraties in Exact Online:' $adm.Count }) `
      -Lijst $adm -Voetnoot 'Verwerkte bestanden gaan naar de map Proceeded. Een bestand met een fout blijft staan en kan na correctie opnieuw verwerkt worden; wat al in Exact staat, wordt dan overgeslagen.' `
      -Ja 'Verwerken' -Nee 'Annuleren' -GeenStandaard
    if (-not $ok) { return }
  }
  $C.lstFouten.ItemsSource = $null; $C.btnMail.IsEnabled = $false; $C.btnProefBekijk.IsEnabled = $false; $C.btnKopieer.IsEnabled = $false; $C.pnlNieuw.Visibility = 'Collapsed'
  Set-Resultaat '#EEF0F7' '#5C6379' $(if ($Proef) { T 'Proef bezig: er wordt niets gewijzigd in Exact ...' } else { T 'Bezig met verwerken ...' })
  foreach ($r in $k) { $r.Status = T 'Wacht ...'; $r.StatusKleur = $Grijs }
  $namen = ($k | ForEach-Object Bestand) -join ';'
  $script:LaatsteRun = @{ Proef = [bool]$Proef; Bestanden = @($k | ForEach-Object Bestand) }
  Start-Eol "-Gui $(if ($Proef) { '-Proef ' })-Bestanden $(Quote $namen)" {
    param($json, $code, $err)
    $res = $json | Where-Object { $_.PSObject.Properties['Bestanden'] -and $_.PSObject.Properties['Fouten'] } | Select-Object -Last 1
    Show-Resultaat $res $code $err
  } $(if ($Proef) { 'Proef' } else { 'Naar Exact sturen' }) -LogLeeg -Voortgang @($k | ForEach-Object Bestand)
}
function Set-Resultaat([string]$bg, [string]$fg, [string]$t) { $C.bnrResultaat.Background = Get-Kwast $bg; $C.txtResultaat.Foreground = Get-Kwast $fg; $C.txtResultaat.Text = $t }
function Show-Resultaat($res, $code, $err) {
  $proef = $script:LaatsteRun.Proef
  $fouten = New-Object 'Collections.Generic.List[EolFout]'
  if ($res) {
    foreach ($f in @($res.Fouten)) {
      $o = New-Object EolFout
      $o.Kop = switch ($f.Soort) { 'Klant' { T 'Klant {0}' $f.Wat } 'Verkoop' { T 'Verkoopboeking {0}' $f.Wat } 'Memoriaal' { T 'Memoriaalboeking {0}' $f.Wat } default { "$(T $f.Soort) $($f.Wat)".Trim() } }
      $o.Bestand = (@($f.Bestand, $(if ($f.Administratie) { T 'administratie {0}' $f.Administratie })) | Where-Object { $_ }) -join '  ·  '
      $o.Melding = Convert-EolTekst $f.Melding; $o.Uitleg = $f.Uitleg   # meldingen van de koppeling vertaald; meldingen van Exact zoals Exact ze geeft
      $fouten.Add($o)
    }
  } else {
    $o = New-Object EolFout; $o.Kop = T 'De verwerking stopte onverwacht'; $o.Melding = if ($err) { $err } else { T 'Afsluitcode {0} (zie verloop)' $code }; $o.Uitleg = T 'Bekijk het verloop links. Zegt het je niets: stuur het door naar IT Partner.'
    $fouten.Add($o)
  }
  $C.lstFouten.ItemsSource = $fouten
  Show-NieuweKlanten $res $proef
  # status per bestand
  $perBestand = @{}; if ($res) { foreach ($b in @($res.Bestanden)) { $perBestand[$b.Bestand] = $b } }
  foreach ($r in @($script:Rijen | Where-Object { $script:LaatsteRun.Bestanden -contains $_.Bestand })) {
    $b = $perBestand[$r.Bestand]
    if (-not $b) { $r.Status = T 'Niet verwerkt'; $r.StatusKleur = $Oranje }
    elseif ($b.Fouten) { $r.Status = $(if ($proef) { T '{0} fout(en)' $b.Fouten } else { T '{0} fout(en) - blijft staan' $b.Fouten }); $r.StatusKleur = $Rood }
    elseif ($proef) { $r.Status = T 'Proef OK'; $r.StatusKleur = $Groen }
    else { $r.Status = T 'Verwerkt'; $r.StatusKleur = $Groen }
    if ($b -and $b.Fouten) { $script:LaatsteStatus[$r.Bestand] = @($r.Status, $r.StatusKleur) } else { $script:LaatsteStatus.Remove($r.Bestand) }
    $r.Kies = $false
  }
  $nOk = @($perBestand.Values | Where-Object { -not $_.Fouten }).Count; $nFout = @($perBestand.Values | Where-Object { $_.Fouten }).Count
  $script:LaatsteResultaat = [pscustomobject]@{ Res = $res; Code = $code; Err = $err; Proef = $proef; Ok = $nOk; MetFout = $nFout; Fouten = $fouten; Tijd = Get-Date }
  if ($fouten.Count) {
    Set-Resultaat '#FDECEB' '#8C1D17' ("$(if ($proef) { T 'Proef: ' })$(T '{0} fout(en) in {1} bestand(en)' $fouten.Count $nFout)" +
      $(if ($nOk) { ', ' + $(if ($proef) { T '{0} bestand(en) zonder fouten' $nOk } else { T '{0} bestand(en) verwerkt' $nOk }) }) + '. ' +
      $(if (-not $proef) { T 'Wat lukte, is geboekt; bestanden met fouten blijven staan en kunnen na correctie opnieuw.' }))
  } elseif ($proef) { Set-Resultaat '#EEF0F7' '#1F2D6C' (T 'Proef geslaagd: {0} bestand(en) zonder fouten. Er is niets gewijzigd in Exact.' $nOk) }
  else { Set-Resultaat '#E7F4EC' '#17683F' (T 'Gelukt: {0} bestand(en) verwerkt en naar Proceeded verplaatst.' $nOk) }
  $C.btnLogOpen.IsEnabled = [bool]($res -and $res.Log -and (Test-Path $res.Log))
  $C.btnProefBekijk.IsEnabled = [bool]($res -and $res.ProefBestand -and (Test-Path $res.ProefBestand))
  $C.btnMail.IsEnabled = $true; $C.btnKopieer.IsEnabled = $true
  $duur = if ($null -ne $script:LaatsteDuur) { Format-Duur $script:LaatsteDuur } elseif ($res -and $res.Duur) { Format-Duur $res.Duur }
  if ($duur) { $script:LaatsteResultaat | Add-Member Duur $duur -Force
    $C.txtResultaatSub.Text = T 'Klaar om {0}  ·  duurde {1}  ·  {2} bestand(en)' $((Get-Date).ToString('HH:mm')) $duur @($script:LaatsteRun.Bestanden).Count
    $C.txtResultaatSub.Foreground = $C.txtResultaat.Foreground; $C.txtResultaatSub.Visibility = 'Visible' }
  Set-Voet "$(T 'Klaar in {0}.' $duur)$(if ($res -and $res.DagRest) { ' ' + (T 'Exact API: nog {0} aanroepen vandaag.' $res.DagRest) })"
  # automatisch mailen
  $cfg = $script:Cfg
  if (-not $proef -and $cfg.GuiMailAan -and (($fouten.Count -and $cfg.GuiMailFout) -or (-not $fouten.Count -and $cfg.GuiMailOk))) {
    try { Send-ResultaatMail } catch { Show-Melding (T 'Mail niet verstuurd: {0}' $_.Exception.Message) 'Mail' 'Warning' }
  }
  if (-not $proef) { Get-Bestanden }   # verwerkte bestanden verdwijnen uit de lijst
}

# ================================================================= mail via Outlook
function ConvertTo-Html([string]$s) { [Net.WebUtility]::HtmlEncode("$s") }
function New-ResultaatHtml($r) {
  $kleur = if ($r.Fouten.Count) { '#B3261E' } else { '#17683F' }
  $titel = if ($r.Fouten.Count) { T '{0} fout(en) bij het doorsturen naar Exact Online' $r.Fouten.Count } else { T 'Doorsturen naar Exact Online gelukt' }
  $rijen = foreach ($f in $r.Fouten) {
    "<tr><td style='padding:8px 10px;border-bottom:1px solid #E2E5EE;vertical-align:top'><b>$(ConvertTo-Html $f.Kop)</b><br><span style='color:#5C6379;font-size:11px'>$(ConvertTo-Html $f.Bestand)</span></td>" +
    "<td style='padding:8px 10px;border-bottom:1px solid #E2E5EE;vertical-align:top;color:#8C1D17'>$((ConvertTo-Html $f.Melding) -replace "`r?`n", '<br>')</td>" +
    "<td style='padding:8px 10px;border-bottom:1px solid #E2E5EE;vertical-align:top'>$(ConvertTo-Html $f.Uitleg)</td></tr>"
  }
  $nieuw = @(Get-NieuweKlanten $r.Res)
  $nieuwHtml = if ($nieuw.Count) {
    $nr = foreach ($k in $nieuw) { "<tr>" + ((@($k.Code, $k.Naam, "$($k.Postcode) $($k.Gemeente)".Trim(), $k.Land, $k.Btw) | ForEach-Object { "<td style='padding:6px 10px;border-bottom:1px solid #E2E5EE'>$(ConvertTo-Html $_)</td>" }) -join '') + "</tr>" }
    "<div style='font-size:14px;font-weight:600;color:#17683F;margin:4px 0 6px 0'>$(ConvertTo-Html (T '{0} nieuwe klant(en) aangemaakt in Exact' $nieuw.Count))</div>" +
    "<table cellspacing='0' style='border-collapse:collapse;width:100%;font-size:13px;margin-bottom:14px'><tr style='background:#E7F4EC;color:#5C6379;text-align:left'>" +
    ((@('Klant', 'Naam', 'Gemeente', 'Land', 'Btw') | ForEach-Object { "<th style='padding:6px 10px'>$(ConvertTo-Html (T $_))</th>" }) -join '') + "</tr>$($nr -join '')</table>"
  } else { '' }
  $tabel = if ($r.Fouten.Count) { "<table cellspacing='0' style='border-collapse:collapse;width:100%;font-size:13px'><tr style='background:#EEF0F7;color:#5C6379;text-align:left'><th style='padding:8px 10px'>$(T 'Wat')</th><th style='padding:8px 10px'>$(T 'Melding van Exact')</th><th style='padding:8px 10px'>$(T 'Wat te doen')</th></tr>$($rijen -join '')</table>" } else { '' }
@"
<div style='font-family:Segoe UI,Arial,sans-serif;color:#1B2137;max-width:900px'>
 <div style='background:#1F2D6C;color:#fff;padding:16px 20px'><div style='font-size:18px;font-weight:600'>GDS &rarr; Exact Online</div><div style='color:#C9CFE6;font-size:12px'>$(ConvertTo-Html $Klant) &middot; $env:COMPUTERNAME &middot; $($r.Tijd.ToString('dd-MM-yyyy HH:mm'))</div></div>
 <div style='height:3px;background:$kleur'></div>
 <div style='padding:16px 20px;background:#fff;border:1px solid #E2E5EE;border-top:0'>
  <div style='font-size:16px;font-weight:600;color:$kleur;margin-bottom:6px'>$titel</div>
  <p style='margin:0 0 14px 0'>$(T '{0} bestand(en) verwerkt' $r.Ok)$(if ($r.MetFout) { ', ' + (T '{0} bestand(en) met fouten. Wat lukte, is geboekt; de bestanden met fouten blijven op de share staan en kunnen na correctie opnieuw verwerkt worden' $r.MetFout) }).</p>
  $nieuwHtml
  $tabel
  <p style='color:#8188A0;font-size:11px;margin-top:16px'>$(T 'Verstuurd door het programma Exact Online-koppeling (IT Partner). De volledige log zit in bijlage.')</p>
 </div>
</div>
"@
}
function Send-OutlookMail([string]$aan, [string]$cc, [string]$onderwerp, [string]$html, [string[]]$bijlagen, [bool]$toon) {
  # meerdere adressen: ; of , of spaties ertussen mag allemaal (Outlook wil ;)
  $aan = (@("$aan" -split '[;,\s]+' | Where-Object { $_ }) -join '; '); $cc = (@("$cc" -split '[;,\s]+' | Where-Object { $_ }) -join '; ')
  if (-not $aan) { throw (T 'Vul bij Instellingen > Meldingen een adres in bij "Aan".') }
  try { $ol = New-Object -ComObject Outlook.Application } catch { throw (T 'Outlook (klassiek) is niet geïnstalleerd of kan niet gestart worden voor deze Windows-gebruiker.') }
  $m = $ol.CreateItem(0); $m.To = $aan; if ($cc) { $m.CC = $cc }; $m.Subject = $onderwerp; $m.HTMLBody = $html
  # bijlage die Outlook niet aanvaardt (bv. vreemd netwerkpad): mail toch versturen, met het pad in de tekst
  foreach ($b in $bijlagen) {
    if (-not $b -or -not (Test-Path -LiteralPath $b)) { continue }
    $echt = (Get-Item -LiteralPath $b).FullName -replace '^Microsoft\.PowerShell\.Core\\FileSystem::', ''
    try { [void]$m.Attachments.Add($echt) }
    catch { $m.HTMLBody = $m.HTMLBody + "<p style=""font:12px Segoe UI;color:#5C6379"">$([Net.WebUtility]::HtmlEncode((T 'Volledige log:'))) $([Net.WebUtility]::HtmlEncode($echt))</p>" }
  }
  if ($toon) { $m.Display() } else { $m.Send() }
}
function Send-ResultaatMail {
  $r = $script:LaatsteResultaat; if (-not $r) { return }
  $cfg = $script:Cfg
  $ond = "[$Klant] Exact Online: " + $(if ($r.Fouten.Count) { T '{0} fout(en) bij het doorsturen' $r.Fouten.Count } else { T 'doorsturen gelukt' })
  $log = if ($r.Res -and $r.Res.Log) { $r.Res.Log } else { $null }
  # klant krijgt de log in zijn taal; het Nederlandse origineel gaat mee voor IT Partner
  $logs = @($(if ($log) { $vert = Get-EolLogVertaald $log; $vert; if ($vert -ne $log) { $log } }))
  Send-OutlookMail $cfg.GuiMailAan $cfg.GuiMailCc $ond (New-ResultaatHtml $r) $logs ([bool]$cfg.GuiMailToon)
  Set-Voet $(if ($cfg.GuiMailToon) { T 'Mail klaargezet in Outlook naar {0}' $cfg.GuiMailAan } else { T 'Mail verstuurd naar {0}' $cfg.GuiMailAan })
}

# ================================================================= vensters: inhoud / proef
function ConvertTo-Tabel($rijen, [string[]]$kolommen) {
  $dt = New-Object Data.DataTable
  foreach ($k in $kolommen) { [void]$dt.Columns.Add((T $k)) }   # kolomkop vertaald, waarde uit de eigenschap $k
  foreach ($r in @($rijen)) {
    $row = $dt.NewRow()
    foreach ($k in $kolommen) {
      $v = $r.$k
      $row[(T $k)] =if ($null -eq $v) { '' } elseif ($v -is [decimal] -or $v -is [double] -or ($k -match 'Bedrag' -and $v -is [ValueType])) { ([decimal]$v).ToString('N2', $NL) } else { "$v" }
    }
    $dt.Rows.Add($row)
  }
  , $dt
}
function Show-Detail([string]$titel, [string]$sub, $tabel1, [scriptblock]$opSelectie, [switch]$Tekst, [switch]$Enkel, [scriptblock]$Afdruk) {
  $d = New-Venster $DetailXaml; $d.Owner = $W; $d.Title = $titel
  $g1 = $d.FindName('g1'); $g2 = $d.FindName('g2'); $tx = $d.FindName('tx')
  if ($Afdruk) {   # $Afdruk geeft een FlowDocument terug
    $script:DetailAfdruk = $Afdruk; $script:DetailTitel = $titel; $ba = $d.FindName('btnAfdruk'); $ba.Visibility = 'Visible'
    $ba.Add_Click({ Invoke-Veilig { Invoke-Afdrukken (& $script:DetailAfdruk) $script:DetailTitel } })
    $bp = $d.FindName('btnPdf'); $bp.Visibility = 'Visible'
    $bp.Add_Click({ Invoke-Veilig { Invoke-Afdrukken (& $script:DetailAfdruk) $script:DetailTitel -Pdf } })
  }
  $d.FindName('t1').Text = $titel; $d.FindName('t2').Text = $sub
  $g1.ItemsSource = $tabel1.DefaultView
  if ($Enkel) { $d.FindName('rOnder').Height = '0'; $d.FindName('rTussen').Height = '0'; $d.FindName('onder').Visibility = 'Collapsed' }
  if ($Tekst) { $g2.Visibility = 'Collapsed'; $tx.Visibility = 'Visible' }
  if ($opSelectie) {
    $script:DetailSel = $opSelectie; $script:DetailG2 = $g2; $script:DetailTx = $tx
    $g1.CanUserSortColumns = $false
    $g1.Add_SelectionChanged({ Invoke-Veilig { $i = $this.SelectedIndex; if ($i -ge 0) { & $script:DetailSel $i $script:DetailG2 $script:DetailTx } } })
    if ($tabel1.Rows.Count) { $g1.SelectedIndex = 0 }
  }
  if ($Schermafdruk) {   # testmodus
    if ($Afdruk -and $env:EOL_GUI_TEST -match 'afdruk') { Invoke-Afdrukken (& $Afdruk) $titel -Pdf:($env:EOL_GUI_TEST -match 'pdf') }
    $d.Owner = $null; $d.WindowStartupLocation = 'Manual'; $d.Left = -3000; $d.Top = 0; $d.Show(); $d.UpdateLayout(); $d.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
    $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap([int]$d.ActualWidth, [int]$d.ActualHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($d); $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $fs = [IO.File]::Create($Schermafdruk.Replace('.png', '-detail.png')); $enc.Save($fs); $fs.Close(); $d.Close(); return
  }
  [void]$d.ShowDialog()
}
# Handleiding: scripts\hulp\<naam>.<taal>.md (NL = <naam>.md). Dezelfde bestanden staan leesbaar op GitHub.
# Ondersteunt: # titel, ## kop, 1. stap, - opsomming (ingesprongen = bij de stap erboven), ![tekst](img/x.png), **vet**, `code`, [tekst](url).
$HulpXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="860" Height="780" MinWidth="560" MinHeight="400" FontFamily="Segoe UI" Background="#F6F7FA" UseLayoutRounding="True" ShowInTaskbar="False">
 <Window.Resources><!--STIJL--></Window.Resources>
 <DockPanel>
  <Border DockPanel.Dock="Top" Background="#1F2D6C" Padding="22,14">
   <DockPanel>
    <TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE897;" FontSize="18" Foreground="#DCB53F" VerticalAlignment="Center" Margin="0,0,12,0"/>
    <TextBlock x:Name="titel" Foreground="White" FontSize="17" FontWeight="SemiBold" VerticalAlignment="Center" TextWrapping="Wrap"/>
   </DockPanel>
  </Border>
  <Border DockPanel.Dock="Top" Height="3"><Border.Background><LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#1F2D6C" Offset="0"/><GradientStop Color="#DCB53F" Offset="1"/></LinearGradientBrush></Border.Background></Border>
  <Border DockPanel.Dock="Bottom" Background="White" BorderBrush="#E2E5EE" BorderThickness="0,1,0,0" Padding="22,12">
   <DockPanel LastChildFill="False">
    <TextBlock DockPanel.Dock="Left" VerticalAlignment="Center" FontSize="12" Foreground="#5C6379" Text="Klik op een afbeelding om ze groot te openen."/>
    <Button x:Name="sluit" DockPanel.Dock="Right" Style="{StaticResource Primair}" Margin="0" MinWidth="100" IsCancel="True" Content="Sluiten"/>
    <Button x:Name="web" DockPanel.Dock="Right" Style="{StaticResource Knop}" Margin="0,0,8,0" Content="Op GitHub openen"/>
   </DockPanel>
  </Border>
  <ScrollViewer x:Name="scroll" VerticalScrollBarVisibility="Auto">
   <Border Margin="22,18,22,22" Background="White" CornerRadius="8" BorderBrush="#E2E5EE" BorderThickness="1" Padding="26,20" MaxWidth="980">
    <StackPanel x:Name="inhoud"/>
   </Border>
  </ScrollViewer>
 </DockPanel>
</Window>
'@
function New-HulpTekst([string]$tekst, [double]$grootte = 13.5, [string]$kleur = '#1B2137', [string]$gewicht = 'Normal') {
  $tb = New-Object Windows.Controls.TextBlock
  $tb.TextWrapping = 'Wrap'; $tb.FontSize = $grootte; $tb.Foreground = Get-Kwast $kleur; $tb.FontWeight = $gewicht; $tb.LineHeight = [Math]::Round($grootte * 1.5)
  foreach ($m in [regex]::Matches($tekst, '\*\*(?<b>.+?)\*\*|`(?<c>[^`]+)`|\[(?<lt>[^\]]+)\]\((?<lu>[^)]+)\)|(?<t>[^*`\[]+|[*`\[])')) {
    if ($m.Groups['b'].Success) { $r = New-Object Windows.Documents.Run $m.Groups['b'].Value; $r.FontWeight = 'SemiBold'; $tb.Inlines.Add($r) }
    elseif ($m.Groups['c'].Success) {
      $r = New-Object Windows.Documents.Run (' ' + $m.Groups['c'].Value + ' '); $r.FontFamily = 'Consolas'; $r.Background = Get-Kwast '#EEF0F7'; $r.Foreground = Get-Kwast '#1F2D6C'; $tb.Inlines.Add($r)
    }
    elseif ($m.Groups['lt'].Success) {
      $h = New-Object Windows.Documents.Hyperlink (New-Object Windows.Documents.Run $m.Groups['lt'].Value)
      $h.NavigateUri = New-Object Uri $m.Groups['lu'].Value; $h.Foreground = Get-Kwast '#1F5FBF'
      $h.Add_RequestNavigate({ param($s, $e) try { Start-Process $e.Uri.AbsoluteUri } catch {} })
      $tb.Inlines.Add($h)
    }
    else { $tb.Inlines.Add((New-Object Windows.Documents.Run $m.Groups['t'].Value)) }
  }
  $tb
}
function New-HulpAfbeelding([string]$pad, [string]$alt) {
  $bi = New-Object Windows.Media.Imaging.BitmapImage; $bi.BeginInit(); $bi.CacheOption = 'OnLoad'; $bi.UriSource = New-Object Uri $pad; $bi.EndInit()
  $img = New-Object Windows.Controls.Image; $img.Source = $bi; $img.Stretch = 'Uniform'; $img.MaxWidth = $bi.PixelWidth; $img.HorizontalAlignment = 'Left'
  [Windows.Media.RenderOptions]::SetBitmapScalingMode($img, 'HighQuality'); $img.ToolTip = $alt
  $b = New-Object Windows.Controls.Border; $b.Child = $img; $b.BorderBrush = Get-Kwast '#D5DAEA'; $b.BorderThickness = '1'; $b.CornerRadius = '4'; $b.Padding = '2'
  $b.Margin = '0,8,0,12'; $b.HorizontalAlignment = 'Left'; $b.Cursor = 'Hand'; $b.Tag = $pad
  $b.Add_MouseLeftButtonUp({ try { Start-Process $this.Tag } catch {} })
  $b
}
function Show-Handleiding([string]$Naam = 'exact-app') {
  $map = Join-Path $Scripts 'hulp'
  $pad = Join-Path $map "$Naam.$($script:Taal).md"
  if ($script:Taal -eq 'nl' -or -not (Test-Path -LiteralPath $pad)) { $pad = Join-Path $map "$Naam.md" }
  if (-not (Test-Path -LiteralPath $pad)) { Show-Melding "$(T 'Handleiding niet gevonden.')`n`n$pad" 'Handleiding' 'Warning'; return }
  $d = New-Venster $HulpXaml; $inh = $d.FindName('inhoud')
  if ($W -and $W.IsLoaded) { $d.Owner = $W; $d.WindowStartupLocation = 'CenterOwner' } else { $d.WindowStartupLocation = 'CenterScreen' }
  $ico = Join-Path $Scripts 'eol.ico'; if (Test-Path $ico) { try { $d.Icon = [Windows.Media.Imaging.BitmapFrame]::Create((New-Object Uri $ico)) } catch {} }
  $stap = $null   # StackPanel van de huidige genummerde stap: ingesprongen regels en afbeeldingen komen daarin
  foreach ($regel in [IO.File]::ReadAllLines($pad, [Text.Encoding]::UTF8)) {
    $tekst = $regel.Trim(); $ingesprongen = $regel -match '^\s+\S'
    if (-not $tekst) { continue }
    $doel = if ($stap -and ($ingesprongen -or $tekst -match '^!\[')) { $stap } else { $stap = $null; $inh }
    if ($tekst -match '^!\[(?<alt>[^\]]*)\]\((?<src>[^)]+)\)$') {
      $f = Join-Path $map ($Matches.src -replace '/', '\')
      if (Test-Path -LiteralPath $f) { [void]$doel.Children.Add((New-HulpAfbeelding $f $Matches.alt)) }
    }
    elseif ($tekst -match '^# (.+)') { $d.FindName('titel').Text = $Matches[1]; $d.Title = $Matches[1] }
    elseif ($tekst -match '^## (.+)') {
      $k = New-HulpTekst $Matches[1] 16 '#1F2D6C' 'SemiBold'; $k.Margin = '0,14,0,8'; [void]$inh.Children.Add($k)
      $lijn = New-Object Windows.Controls.Border; $lijn.Height = 2; $lijn.Width = 48; $lijn.HorizontalAlignment = 'Left'; $lijn.Background = Get-Kwast '#DCB53F'; $lijn.Margin = '0,-4,0,10'
      [void]$inh.Children.Add($lijn)
    }
    elseif (-not $ingesprongen -and $tekst -match '^(\d+)\.\s+(.+)') {
      $rij = New-Object Windows.Controls.DockPanel; $rij.Margin = '0,4,0,8'
      $bol = New-Object Windows.Controls.Border; $bol.Width = 26; $bol.Height = 26; $bol.CornerRadius = '13'; $bol.Background = Get-Kwast '#1F2D6C'; $bol.VerticalAlignment = 'Top'; $bol.Margin = '0,0,12,0'
      $nr = New-Object Windows.Controls.TextBlock; $nr.Text = $Matches[1]; $nr.Foreground = Get-Kwast '#DCB53F'; $nr.FontWeight = 'Bold'; $nr.HorizontalAlignment = 'Center'; $nr.VerticalAlignment = 'Center'
      $bol.Child = $nr; [Windows.Controls.DockPanel]::SetDock($bol, 'Left'); [void]$rij.Children.Add($bol)
      $stap = New-Object Windows.Controls.StackPanel; $t = New-HulpTekst $Matches[2]; $t.Margin = '0,3,0,0'; [void]$stap.Children.Add($t)
      [void]$rij.Children.Add($stap); [void]$inh.Children.Add($rij)
    }
    elseif ($tekst -match '^[-*]\s+(.+)') {
      $rij = New-Object Windows.Controls.DockPanel; $rij.Margin = '0,2,0,4'
      $p = New-Object Windows.Controls.TextBlock; $p.Text = [string][char]0x2022; $p.Foreground = Get-Kwast '#DCB53F'; $p.FontSize = 15; $p.Margin = '2,0,10,0'
      [Windows.Controls.DockPanel]::SetDock($p, 'Left'); [void]$rij.Children.Add($p); [void]$rij.Children.Add((New-HulpTekst $Matches[1])); [void]$doel.Children.Add($rij)
    }
    else { $t = New-HulpTekst $tekst; $t.Margin = '0,0,0,10'; [void]$doel.Children.Add($t) }
  }
  $rel = $pad.Substring($Scripts.Length).TrimStart('\') -replace '\\', '/'
  $d.FindName('web').Add_Click({ try { Start-Process "https://github.com/IT-Partner-BV/ITP-EOL-Koppeling/blob/main/scripts/$rel" } catch {} }.GetNewClosure())
  $d.FindName('sluit').Add_Click({ $d.Close() }.GetNewClosure())
  if ($Schermafdruk) {   # testmodus: hele inhoud als PNG
    $d.Owner = $null; $d.WindowStartupLocation = 'Manual'; $d.Left = -3000; $d.Top = 0; $d.SizeToContent = 'Height'; $d.ShowActivated = $false; $d.Show(); $d.UpdateLayout()
    $d.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
    $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap([int]$d.ActualWidth, [int]$d.ActualHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($d); $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $fs = [IO.File]::Create($Schermafdruk.Replace('.png', '-hulp.png')); $enc.Save($fs); $fs.Close(); $d.Close(); return
  }
  [void]$d.ShowDialog()
}
# ================================================================= afdrukken
# FlowDocument opbouwen (titel + tabellen), afdrukken via de gewone printerkeuze (liggend), met per pagina een voettekst
# "bestand ... Pagina x van y". Microsoft Print to PDF = als PDF bewaren.
function Initialize-AfdrukType {
  if ('EolVoetPaginator' -as [type]) { return }
  Add-Type -AssemblyName ReachFramework, System.Printing
  $refs = @([Windows.Window].Assembly.Location, [Windows.Media.Visual].Assembly.Location, [Windows.Threading.Dispatcher].Assembly.Location, [System.Xaml.XamlReader].Assembly.Location)
  Add-Type -ReferencedAssemblies $refs -TypeDefinition @'
using System; using System.Globalization; using System.Windows; using System.Windows.Documents; using System.Windows.Media;
public class EolVoetPaginator : DocumentPaginator {
  private readonly DocumentPaginator p; private readonly string links; private readonly string paginaFmt; private readonly double marge;
  public EolVoetPaginator(DocumentPaginator p, string links, string paginaFmt, double marge) {
    this.p = p; this.links = links; this.paginaFmt = paginaFmt; this.marge = marge; p.ComputePageCount(); }
  public override DocumentPage GetPage(int n) {
    DocumentPage pg = p.GetPage(n);
    ContainerVisual cv = new ContainerVisual(); cv.Children.Add(pg.Visual);
    DrawingVisual dv = new DrawingVisual(); Typeface tf = new Typeface("Segoe UI");
    using (DrawingContext dc = dv.RenderOpen()) {
      double y = pg.Size.Height - marge * 0.6;
      dc.DrawLine(new Pen(new SolidColorBrush(Color.FromRgb(0xDC, 0xB5, 0x3F)), 1), new Point(marge, y - 4), new Point(pg.Size.Width - marge, y - 4));
      FormattedText a = new FormattedText(links, CultureInfo.CurrentCulture, FlowDirection.LeftToRight, tf, 9, Brushes.Gray, 1.0);
      FormattedText b = new FormattedText(string.Format(paginaFmt, n + 1, p.PageCount), CultureInfo.CurrentCulture, FlowDirection.LeftToRight, tf, 9, Brushes.Gray, 1.0);
      dc.DrawText(a, new Point(marge, y)); dc.DrawText(b, new Point(pg.Size.Width - marge - b.Width, y));
    }
    cv.Children.Add(dv);
    return new DocumentPage(cv, pg.Size, pg.BleedBox, pg.ContentBox);
  }
  public override bool IsPageCountValid { get { return p.IsPageCountValid; } }
  public override int PageCount { get { return p.PageCount; } }
  public override Size PageSize { get { return p.PageSize; } set { p.PageSize = value; } }
  public override IDocumentPaginatorSource Source { get { return p.Source; } }
}
'@
}
function New-AfdrukDoc([string]$titel, [string[]]$regels) {
  $doc = New-Object Windows.Documents.FlowDocument; $doc.FontFamily = 'Segoe UI'; $doc.FontSize = 10; $doc.Foreground = Get-Kwast '#1B2137'
  $p = New-Object Windows.Documents.Paragraph (New-Object Windows.Documents.Run $titel); $p.FontSize = 16; $p.FontWeight = 'SemiBold'; $p.Foreground = Get-Kwast '#1F2D6C'; $p.Margin = '0,0,0,2'
  $doc.Blocks.Add($p)
  foreach ($r in @($regels) + @(T 'Afgedrukt op {0}' (Get-Date).ToString('dd-MM-yyyy HH:mm'))) {
    $p = New-Object Windows.Documents.Paragraph (New-Object Windows.Documents.Run $r); $p.FontSize = 10; $p.Foreground = Get-Kwast '#5C6379'; $p.Margin = '0'; $doc.Blocks.Add($p)
  }
  $p = New-Object Windows.Documents.Paragraph; $p.Margin = '0,6,0,8'; $p.BorderBrush = Get-Kwast '#DCB53F'; $p.BorderThickness = '0,0,0,1.5'; $doc.Blocks.Add($p)
  $doc
}
# $kol = @(@('Kop', relatieve breedte, rechts uitlijnen), ...); $rijen = @(@('waarde', ...), ...)
function Add-AfdrukTabel($doc, $kol, $rijen, [string]$kopKleur = '#EEF0F7') {
  $t = New-Object Windows.Documents.Table; $t.CellSpacing = 0; $t.Margin = '0,0,0,10'; $t.BorderBrush = Get-Kwast '#D5DAEA'; $t.BorderThickness = '0.5'
  foreach ($k in $kol) { $c = New-Object Windows.Documents.TableColumn; $c.Width = New-Object Windows.GridLength ([double]$k[1]), 'Star'; $t.Columns.Add($c) }
  $grp = New-Object Windows.Documents.TableRowGroup; $t.RowGroups.Add($grp)
  $nieuweRij = {
    param($waarden, [bool]$kop, [bool]$even)
    $rij = New-Object Windows.Documents.TableRow
    if ($kop) { $rij.Background = Get-Kwast $kopKleur; $rij.FontWeight = 'SemiBold' } elseif ($even) { $rij.Background = Get-Kwast '#F8F9FC' }
    for ($i = 0; $i -lt $kol.Count; $i++) {
      $p = New-Object Windows.Documents.Paragraph (New-Object Windows.Documents.Run "$(@($waarden)[$i])"); $p.Margin = '0'
      if ($kol[$i][2]) { $p.TextAlignment = 'Right' }
      $cel = New-Object Windows.Documents.TableCell $p; $cel.Padding = '4,2,4,2'; $cel.BorderBrush = Get-Kwast '#E2E5EE'; $cel.BorderThickness = '0,0,0,0.5'
      $rij.Cells.Add($cel)
    }
    $grp.Rows.Add($rij)
  }
  & $nieuweRij @($kol | ForEach-Object { $_[0] }) $true $false
  $n = 0; foreach ($r in $rijen) { $n++; & $nieuweRij $r $false ($n % 2 -eq 0) }
  $doc.Blocks.Add($t)
}
function Format-AfdrukBedrag($v) { if ("$v" -eq '') { '' } else { try { ([decimal]$v).ToString('N2', $NL) } catch { "$v" } } }
function Invoke-Afdrukken($doc, [string]$naam, [switch]$Pdf) {
  Initialize-AfdrukType
  $marge = 40
  if ($env:EOL_GUI_TEST -match 'afdruk' -and -not $Pdf) {   # testmodus: A4 liggend, eerste 2 pagina's als PNG
    $b = 1123; $h = 794
  } elseif ($Pdf) {   # PDF: eigen 'opslaan als' met voorgestelde naam, daarna stil via Microsoft Print to PDF (zie Save-EolPdf)
    if (-not (@([System.Drawing.Printing.PrinterSettings]::InstalledPrinters) -contains 'Microsoft Print to PDF')) {
      Show-Melding (T 'De printer "Microsoft Print to PDF" is niet geïnstalleerd op deze pc. Gebruik Afdrukken en kies een andere PDF-printer.') 'PDF' 'Warning'; return }
    $voorstel = (("$naam" -replace '\.xml\b', '' -replace '[\\/:*?"<>|]', '-' -replace '\s+', ' ').Trim() + ' ' + (Get-Date -Format 'yyyy-MM-dd HHmm')).Trim()
    $sd = New-Object Microsoft.Win32.SaveFileDialog; $sd.Title = T 'PDF bewaren'; $sd.Filter = 'PDF (*.pdf)|*.pdf'; $sd.DefaultExt = '.pdf'; $sd.AddExtension = $true
    $sd.FileName = $voorstel; $sd.InitialDirectory = $(if ($script:PdfMap -and (Test-Path $script:PdfMap)) { $script:PdfMap } else { [Environment]::GetFolderPath('MyDocuments') })
    if ($env:EOL_GUI_PDF) { $sd.FileName = $env:EOL_GUI_PDF } elseif (-not $sd.ShowDialog($W)) { return }   # test: vast pad, geen venster
    $script:PdfMap = Split-Path $sd.FileName
    $b = 1122.52; $h = 793.7   # A4 liggend in WPF-eenheden (1/96 inch)
  } else {
    $pd = New-Object Windows.Controls.PrintDialog; $pd.UserPageRangeEnabled = $true
    try { $pd.PrintTicket.PageOrientation = [System.Printing.PageOrientation]::Landscape } catch {}
    if (-not $pd.ShowDialog()) { return }
    $b = $pd.PrintableAreaWidth; $h = $pd.PrintableAreaHeight
  }
  $doc.PageWidth = $b; $doc.PageHeight = $h; $doc.ColumnWidth = $b; $doc.PagePadding = New-Object Windows.Thickness $marge, $marge, $marge, ($marge + 14)
  $pag = New-Object EolVoetPaginator (([Windows.Documents.IDocumentPaginatorSource]$doc).DocumentPaginator), $naam, (T 'Pagina {0} van {1}'), $marge
  if ($env:EOL_GUI_TEST -match 'afdruk' -and -not $Pdf) {
    for ($i = 0; $i -lt [Math]::Min(2, $pag.PageCount); $i++) {
      $v = $pag.GetPage($i).Visual; $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap($b, $h, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
      $wit = New-Object Windows.Media.DrawingVisual; $dc = $wit.RenderOpen(); $dc.DrawRectangle([Windows.Media.Brushes]::White, $null, (New-Object Windows.Rect 0, 0, $b, $h)); $dc.Close(); $bmp.Render($wit); $bmp.Render($v)
      $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
      $fs = [IO.File]::Create(($Schermafdruk -replace '\.png$', "-afdruk$($i + 1).png")); $enc.Save($fs); $fs.Close()
    }
    [IO.File]::WriteAllText(($Schermafdruk -replace '\.png$', '-afdruk.txt'), "paginas=$($pag.PageCount)")
    return
  }
  if ($Pdf) { Save-EolPdf $pag $naam $sd.FileName $b $h; return }
  $pd.PrintDocument($pag, $naam)
}
# PDF zonder afdrukvenster: elke pagina als beeld (200 dpi) naar Microsoft Print to PDF met PrintToFile = vaste bestandsnaam.
# (De printer zelf kan geen naam voorstellen, en XpsPrint met uitvoerbestand is verouderd en faalt op Windows 11.)
function Save-EolPdf($pag, [string]$naam, [string]$pad, [double]$b, [double]$h) {
  Add-Type -AssemblyName System.Drawing
  $W.Cursor = [Windows.Input.Cursors]::Wait
  try {
    $pag.ComputePageCount()
    $script:PdfPag = $pag; $script:PdfNr = 0; $script:PdfB = $b; $script:PdfH = $h
    $pd = New-Object System.Drawing.Printing.PrintDocument; $pd.DocumentName = $naam
    $pd.PrinterSettings.PrinterName = 'Microsoft Print to PDF'; $pd.PrinterSettings.PrintToFile = $true; $pd.PrinterSettings.PrintFileName = $pad
    $pd.DefaultPageSettings.Landscape = $true; $pd.DefaultPageSettings.Margins = New-Object System.Drawing.Printing.Margins 0, 0, 0, 0
    $a4 = @($pd.PrinterSettings.PaperSizes | Where-Object { $_.Kind -eq 'A4' })[0]; if ($a4) { $pd.DefaultPageSettings.PaperSize = $a4 }
    $pd.PrintController = New-Object System.Drawing.Printing.StandardPrintController   # geen 'bezig met afdrukken'-venster
    $pd.Add_PrintPage({ param($z, $e)
      $dpi = 200; $pb = $script:PdfB; $ph = $script:PdfH
      $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]($pb * $dpi / 96)), ([int]($ph * $dpi / 96)), $dpi, $dpi, ([Windows.Media.PixelFormats]::Pbgra32)
      $wit = New-Object Windows.Media.DrawingVisual; $dc = $wit.RenderOpen(); $dc.DrawRectangle([Windows.Media.Brushes]::White, $null, (New-Object Windows.Rect 0, 0, $pb, $ph)); $dc.Close()
      $bmp.Render($wit); $bmp.Render($script:PdfPag.GetPage($script:PdfNr).Visual)
      $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
      $ms = New-Object IO.MemoryStream; $enc.Save($ms); $img = [System.Drawing.Image]::FromStream($ms)
      try { $e.Graphics.DrawImage($img, $e.PageBounds) } finally { $img.Dispose(); $ms.Dispose() }
      $script:PdfNr++; $e.HasMorePages = $script:PdfNr -lt $script:PdfPag.PageCount })
    if (Test-Path -LiteralPath $pad) { Remove-Item -LiteralPath $pad -ErrorAction Stop }   # overschrijven (de printer weigert soms een bestaand bestand)
    $pd.Print()
  } finally { $W.Cursor = $null }
  if (-not (Test-Path -LiteralPath $pad)) { throw (T 'Het PDF-bestand werd niet aangemaakt: {0}' $pad) }
  Set-Voet (T 'PDF bewaard: {0}' $pad)
  if ($env:EOL_GUI_TEST -notmatch 'pdf') { Start-Process -FilePath $pad }
}
# Inhoud van één of meer bestanden ($script:ToonSets: Bestand, Soort, Dealer, Administratie, Fout, Klanten, Boekingen).
function Add-AccAfdruk($doc, $klanten) {
  # rijen in een List: bij 1 klant zou PowerShell de enige rij uitpakken (elk veld een eigen rij)
  $rijen = New-Object Collections.Generic.List[object]
  foreach ($k in $klanten) {
    $adres = (@($k.AddressLine1, $k.AddressLine2) | Where-Object { "$_".Trim() }) -join ', '   # apart: de komma gaat voor -join
    $rijen.Add(@($k.Code, $k.Name, $adres, $k.Postcode, $k.City, $k.Country, $k.VATNumber, $k.PaymentConditionSales, $k.Language, $k.Phone))
  }
  Add-AfdrukTabel $doc @(@((T 'Code'), 0.8), @((T 'Naam'), 2.4), @((T 'Adres'), 2.6), @((T 'Postcode'), 0.8), @((T 'Gemeente'), 1.5), @((T 'Land'), 0.5), @((T 'Btw-nummer'), 1.4), @((T 'Betaalconditie'), 0.9), @((T 'Taal'), 0.6), @((T 'Telefoon'), 1.2)) $rijen
}
function Add-MutAfdruk($doc, $boekingen) {
  foreach ($b in $boekingen) {
    $p = New-Object Windows.Documents.Paragraph; $p.Margin = '0,6,0,3'; $p.KeepWithNext = $true
    $kopTekst = New-Object Windows.Documents.Run "$(T 'Boekstuk') $($b.Boekstuk)"; $kopTekst.FontWeight = 'SemiBold'; $kopTekst.FontSize = 11; $kopTekst.Foreground = Get-Kwast '#1F2D6C'; $p.Inlines.Add($kopTekst)
    $delen = @((T $b.Soort), "$(T 'Dagboek') $($b.Dagboek)", $b.Datum, $(if ("$($b.Klant)".Trim()) { "$(T 'Klant') $($b.Klant)" }), $b.Omschrijving, "$(T 'Bedrag') $(Format-AfdrukBedrag $b.Bedrag)") | Where-Object { "$_".Trim() }
    $p.Inlines.Add((New-Object Windows.Documents.Run ('   ' + ($delen -join '  ·  '))))
    if ($b.Controle) { $l = New-Object Windows.Documents.Run "   $(T 'LET OP:') $($b.Controle)"; $l.Foreground = Get-Kwast $Rood; $l.FontWeight = 'SemiBold'; $p.Inlines.Add($l) }
    $doc.Blocks.Add($p)
    $rijen = New-Object Collections.Generic.List[object]
    foreach ($l in @($b.Regels)) { $rijen.Add(@($l.Lijn, $l.GL, $l.Omschrijving, $l.Klant, $l.Kostenplaats, $l.Kostendrager, $l.Btw, (Format-AfdrukBedrag $l.Bedrag), (Format-AfdrukBedrag $l.BtwBedrag))) }
    Add-AfdrukTabel $doc @(@((T 'Lijn'), 0.5), @((T 'GL'), 0.9), @((T 'Omschrijving'), 3.2), @((T 'Klant'), 0.9), @((T 'Kostenplaats'), 1), @((T 'Kostendrager'), 1.1), @((T 'Btw'), 0.6), @((T 'Bedrag'), 1.1, $true), @((T 'BtwBedrag'), 1.1, $true)) $rijen
  }
}
function Get-InhoudSamenvatting($s) {
  if ($s.Fout) { return "$(T 'Kon het bestand niet lezen.') $(Convert-EolTekst $s.Fout)" }
  if ($s.Soort -eq 'ACC') { return (T '{0} klant(en)' @($s.Klanten).Count) }
  $fout = @($s.Boekingen | Where-Object { $_.Controle }).Count
  (T '{0} boeking(en)' @($s.Boekingen).Count) + $(if ($fout) { ', ' + (T '{0} met een probleem' $fout) }) + '. ' + (T 'Bedragen zoals in GDS: debet positief.')
}
function Add-InhoudBody($doc, $s) {
  if ($s.Fout) { $p = New-Object Windows.Documents.Paragraph (New-Object Windows.Documents.Run (Get-InhoudSamenvatting $s)); $p.Foreground = Get-Kwast $Rood; $doc.Blocks.Add($p) }
  elseif ($s.Soort -eq 'ACC') { Add-AccAfdruk $doc $s.Klanten }
  else { Add-MutAfdruk $doc $s.Boekingen }
}
function New-InhoudAfdruk {
  $sets = @($script:ToonSets)
  if ($sets.Count -eq 1) {
    $s = $sets[0]
    $doc = New-AfdrukDoc "$(if ($s.Soort -eq 'ACC') { T 'Klanten (ACC)' } else { T 'Boekingen (MUT)' }): $($s.Bestand)" @((T 'Dealer {0}, administratie {1}' $s.Dealer $s.Administratie), (Get-InhoudSamenvatting $s))
    Add-InhoudBody $doc $s; return $doc
  }
  # Meerdere bestanden: overzicht bovenaan, daarna elk bestand vanaf een nieuwe pagina (het eerste meteen onder het overzicht)
  $doc = New-AfdrukDoc (T 'Inhoud van {0} bestanden' $sets.Count) @()
  Add-AfdrukTabel $doc @(@((T 'Bestand'), 2.6), @((T 'Dealer'), 0.8), @((T 'Administratie'), 0.9), @((T 'Inhoud'), 4)) @(foreach ($s in $sets) { , @($s.Bestand, $s.Dealer, $s.Administratie, (Get-InhoudSamenvatting $s)) })
  $eerste = $true
  foreach ($s in $sets) {
    $p = New-Object Windows.Documents.Paragraph; $p.Margin = '0,10,0,0'; $p.KeepWithNext = $true; $p.BreakPageBefore = -not $eerste
    $r1 = New-Object Windows.Documents.Run "$(if ($s.Soort -eq 'ACC') { T 'Klanten (ACC)' } else { T 'Boekingen (MUT)' }): $($s.Bestand)"; $r1.FontSize = 14; $r1.FontWeight = 'SemiBold'; $r1.Foreground = Get-Kwast '#1F2D6C'; $p.Inlines.Add($r1)
    $doc.Blocks.Add($p)
    $p = New-Object Windows.Documents.Paragraph (New-Object Windows.Documents.Run "$(T 'Dealer {0}, administratie {1}' $s.Dealer $s.Administratie) - $(Get-InhoudSamenvatting $s)"); $p.Foreground = Get-Kwast '#5C6379'; $p.Margin = '0,0,0,6'; $p.KeepWithNext = $true
    $p.BorderBrush = Get-Kwast '#DCB53F'; $p.BorderThickness = '0,0,0,1'; $p.Padding = '0,0,0,4'; $doc.Blocks.Add($p)
    Add-InhoudBody $doc $s; $eerste = $false
  }
  $doc
}
# Velden van een klant onder elkaar (onderste tabel bij meerdere bestanden)
function Get-KlantVelden($k) {
  $v = [ordered]@{ Code = $k.Code; Naam = $k.Name; Adres = $k.AddressLine1; 'Adres 2' = $k.AddressLine2; Postcode = $k.Postcode; Gemeente = $k.City; Land = $k.Country
                   'Btw-nummer' = $k.VATNumber; Betaalconditie = $k.PaymentConditionSales; Taal = $k.Language; Telefoon = $k.Phone; Fax = $k.Fax; Status = $k.Status; Geblokkeerd = $k.Blocked }
  ConvertTo-Tabel @(foreach ($n in $v.Keys) { [pscustomobject]@{ Veld = (T $n); Waarde = "$($v[$n])" } }) @('Veld', 'Waarde')
}
# Inhoud bekijken: 2 of meer bestanden aangevinkt = allemaal in één venster; anders het geselecteerde (of eerste aangevinkte).
# -Enkel (dubbelklik) = enkel de geselecteerde regel.
function Show-Inhoud([switch]$Enkel) {
  $gekozen = @($script:Rijen | Where-Object { $_.Kies })
  if (-not $Enkel -and $gekozen.Count -ge 2) { $rijen = $gekozen }
  else {
    $r = $C.dgBestanden.SelectedItem; if (-not $r) { $r = $gekozen | Select-Object -First 1 }
    if (-not $r) { Show-Melding 'Selecteer eerst een bestand in de lijst.'; return }
    $rijen = @($r)
  }
  $script:ToonRijen = $rijen
  $wat = if ($rijen.Count -eq 1) { T 'Inhoud van {0} lezen' $rijen[0].Bestand } else { T 'Inhoud van {0} bestanden lezen' $rijen.Count }
  Start-Eol "-Lijst -Toon $(Quote (@($rijen | ForEach-Object { $_.Bestand }) -join '|'))" {
    param($json, $code, $err)
    $j = $json | Select-Object -Last 1
    if (-not $j -or ($j.Fout -and $j.Soort -ne 'MEER')) { Show-Melding "$(T 'Kon het bestand niet lezen.')`n`n$(if ($j) { Convert-EolTekst $j.Fout } else { $err })" 'Inhoud' 'Warning'; return }
    $lijst = if ($j.Soort -eq 'MEER') { @($j.Bestanden) } else { $j | Add-Member Bestand $script:ToonRijen[0].Bestand -Force; @($j) }
    $script:ToonSets = @(foreach ($b in $lijst) {
      $rr = @($script:ToonRijen | Where-Object { $_.Bestand -eq $b.Bestand })[0]
      [pscustomobject]@{ Bestand = $b.Bestand; Soort = $b.Soort; Dealer = $rr.Dealer; Administratie = $rr.Administratie; Fout = $b.Fout
                         Klanten = @($b.Klanten | Where-Object { $_ }); Boekingen = @($b.Boekingen | Where-Object { $_ }) }
    })
    $sets = $script:ToonSets
    $kolKlant = @('Code', 'Name', 'AddressLine1', 'AddressLine2', 'Postcode', 'City', 'Country', 'VATNumber', 'PaymentConditionSales', 'Language', 'Phone', 'Fax', 'Status', 'Blocked')
    if ($sets.Count -eq 1) {   # één bestand: zoals voorheen
      $s = $sets[0]
      if ($s.Soort -eq 'ACC') {
        Show-Detail $s.Bestand (T 'Klanten (ACC) - dealer {0}, administratie {1} - {2} klant(en). Zo komen ze in Exact; een leeg veld maakt het veld in Exact ook leeg.' $s.Dealer $s.Administratie $s.Klanten.Count) (ConvertTo-Tabel $s.Klanten $kolKlant) -Enkel -Afdruk { New-InhoudAfdruk }
      } else {
        $script:ToonBoekingen = $s.Boekingen
        $rij = foreach ($b in $s.Boekingen) { [pscustomobject]@{ Boekstuk = $b.Boekstuk; Soort = (T $b.Soort); Dagboek = $b.Dagboek; Datum = $b.Datum; Klant = $b.Klant; Omschrijving = $b.Omschrijving; Bedrag = [decimal]$b.Bedrag; Regels = @($b.Regels).Count; Controle = $(if ($b.Controle) { "$(T 'LET OP:') $($b.Controle)" } else { 'OK' }) } }
        $fout = @($s.Boekingen | Where-Object { $_.Controle }).Count
        Show-Detail $s.Bestand ((T 'Boekingen (MUT) - dealer {0}, administratie {1} - {2} boeking(en)' $s.Dealer $s.Administratie $s.Boekingen.Count) + $(if ($fout) { ', ' + (T '{0} met een probleem' $fout) }) + '. ' + (T 'Klik op een boeking voor de regels (bedragen zoals in GDS: debet positief).')) (ConvertTo-Tabel $rij @('Boekstuk', 'Soort', 'Dagboek', 'Datum', 'Klant', 'Omschrijving', 'Bedrag', 'Regels', 'Controle')) {
          param($i, $g2, $tx)
          $g2.ItemsSource = (ConvertTo-Tabel $script:ToonBoekingen[$i].Regels @('Lijn', 'GL', 'Omschrijving', 'Klant', 'Kostenplaats', 'Kostendrager', 'Btw', 'Bedrag', 'BtwBedrag')).DefaultView
        } -Afdruk { New-InhoudAfdruk }
      }
      return
    }
    $nKl = ($sets | ForEach-Object { $_.Klanten.Count } | Measure-Object -Sum).Sum; $nBk = ($sets | ForEach-Object { $_.Boekingen.Count } | Measure-Object -Sum).Sum
    $nPr = @($sets | ForEach-Object { $_.Boekingen } | Where-Object { $_.Controle }).Count; $nFt = @($sets | Where-Object { $_.Fout }).Count
    $titel = T 'Inhoud van {0} bestanden' $sets.Count
    $sub = $(if ($nBk) { T '{0} boeking(en), {1} klant(en)' $nBk $nKl } else { T '{0} klant(en)' $nKl }) + $(if ($nPr) { ', ' + (T '{0} met een probleem' $nPr) }) + $(if ($nFt) { ', ' + (T '{0} bestand(en) onleesbaar' $nFt) }) + '. '
    if (-not @($sets | Where-Object { $_.Soort -ne 'ACC' -or $_.Fout }).Count) {   # enkel ACC: één klantentabel met het bestand erbij
      $rij = foreach ($s in $sets) { foreach ($k in $s.Klanten) { $o = [ordered]@{ Bestand = $s.Bestand; Dealer = $s.Dealer }; foreach ($c in $kolKlant) { $o[$c] = $k.$c }; [pscustomobject]$o } }
      Show-Detail $titel ($sub + (T 'Zo komen ze in Exact; een leeg veld maakt het veld in Exact ook leeg.')) (ConvertTo-Tabel $rij (@('Bestand', 'Dealer') + $kolKlant)) -Enkel -Afdruk { New-InhoudAfdruk }
      return
    }
    # MUT (eventueel met ACC): één lijst met alle boekingen en klanten, onderaan het detail van de gekozen regel
    $script:ToonItems = New-Object Collections.Generic.List[object]
    $rij = foreach ($s in $sets) {
      if ($s.Fout) { $script:ToonItems.Add(@{ Soort = 'Fout'; Obj = $s }); [pscustomobject]@{ Bestand = $s.Bestand; Dealer = $s.Dealer; Soort = (T 'Fout'); Omschrijving = (Get-InhoudSamenvatting $s); Controle = (T 'Fout') }; continue }
      foreach ($k in $s.Klanten) { $script:ToonItems.Add(@{ Soort = 'ACC'; Obj = $k }); [pscustomobject]@{ Bestand = $s.Bestand; Dealer = $s.Dealer; Soort = (T 'Klant'); Nummer = $k.Code; Omschrijving = $k.Name; Controle = 'OK' } }
      foreach ($b in $s.Boekingen) { $script:ToonItems.Add(@{ Soort = 'MUT'; Obj = $b })
        [pscustomobject]@{ Bestand = $s.Bestand; Dealer = $s.Dealer; Soort = (T $b.Soort); Nummer = $b.Boekstuk; Dagboek = $b.Dagboek; Datum = $b.Datum; Klant = $b.Klant; Omschrijving = $b.Omschrijving; Bedrag = [decimal]$b.Bedrag; Regels = @($b.Regels).Count; Controle = $(if ($b.Controle) { "$(T 'LET OP:') $($b.Controle)" } else { 'OK' }) } }
    }
    Show-Detail $titel ($sub + (T 'Klik op een regel voor het detail (bedragen zoals in GDS: debet positief).')) (ConvertTo-Tabel $rij @('Bestand', 'Dealer', 'Soort', 'Nummer', 'Dagboek', 'Datum', 'Klant', 'Omschrijving', 'Bedrag', 'Regels', 'Controle')) {
      param($i, $g2, $tx)
      $it = $script:ToonItems[$i]
      $g2.ItemsSource = switch ($it.Soort) {
        'MUT' { (ConvertTo-Tabel $it.Obj.Regels @('Lijn', 'GL', 'Omschrijving', 'Klant', 'Kostenplaats', 'Kostendrager', 'Btw', 'Bedrag', 'BtwBedrag')).DefaultView }
        'ACC' { (Get-KlantVelden $it.Obj).DefaultView }
        default { (ConvertTo-Tabel @([pscustomobject]@{ Veld = (T 'Fout'); Waarde = (Get-InhoudSamenvatting $it.Obj) }) @('Veld', 'Waarde')).DefaultView }
      }
    } -Afdruk { New-InhoudAfdruk }
  } $wat
}
# Klanten uit de ACC-bestanden van de laatste run: wie is echt NIEUW in Exact (zoals de oude tool toonde) en wie is bijgewerkt.
function Get-NieuweKlanten($res) { if ($res -and $res.PSObject.Properties['Klanten']) { @($res.Klanten | Where-Object { $_.Actie -eq 'Nieuw' }) } else { @() } }
function Show-NieuweKlanten($res, [bool]$proef) {
  $alle = if ($res -and $res.PSObject.Properties['Klanten']) { @($res.Klanten) } else { @() }
  $nieuw = @(Get-NieuweKlanten $res); $bij = @($alle | Where-Object { $_.Actie -eq 'Bijgewerkt' }).Count
  if (-not $alle.Count) { $C.pnlNieuw.Visibility = 'Collapsed'; return }
  $C.txtNieuw.Text = $(if ($nieuw.Count) { if ($proef) { T '{0} nieuwe klant(en) zouden aangemaakt worden in Exact' $nieuw.Count } else { T '{0} nieuwe klant(en) aangemaakt in Exact' $nieuw.Count } }
                       else { T 'Geen nieuwe klanten: alle klanten bestonden al in Exact' }) +
                     $(if ($bij) { '  ·  ' + $(if ($proef) { T '{0} zouden bijgewerkt worden' $bij } else { T '{0} bijgewerkt' $bij }) })
  $toon = @($nieuw | Select-Object -First 8 | ForEach-Object { "$($_.Code)  $($_.Naam)$(if ($_.Gemeente) { "  ·  $($_.Gemeente)" })" })
  if ($nieuw.Count -gt 8) { $toon += T '... en nog {0}' ($nieuw.Count - 8) }
  $C.txtNieuwLijst.Text = $toon -join "`n"; $C.txtNieuwLijst.Visibility = $(if ($toon.Count) { 'Visible' } else { 'Collapsed' })
  $C.pnlNieuw.Visibility = 'Visible'
}
function Show-KlantenLijst {
  $r = $script:LaatsteResultaat; if (-not $r -or -not $r.Res -or -not $r.Res.PSObject.Properties['Klanten']) { return }
  # nieuwe klanten eerst, daarna de bijgewerkte; elk op code
  $rijen = @(@($r.Res.Klanten) | Sort-Object @{ e = { if ($_.Actie -eq 'Nieuw') { 0 } else { 1 } } }, Code | ForEach-Object {
    [pscustomobject]@{ Wat = $(if ($_.Actie -eq 'Nieuw') { T 'Nieuw' } else { T 'Bijgewerkt' }); Klant = $_.Code; Naam = $_.Naam; Adres = $_.Adres; Postcode = $_.Postcode; Gemeente = $_.Gemeente; Land = $_.Land; Btw = $_.Btw; Dealer = $_.Dealer; Bestand = $_.Bestand } })
  $nNieuw = @($rijen | Where-Object { $_.Wat -eq (T 'Nieuw') }).Count
  $titel = if ($r.Proef) { T 'Klanten (proef)' } else { T 'Klanten naar Exact' }
  $sub = "$($r.Tijd.ToString('dd-MM-yyyy HH:mm'))  ·  " + (T '{0} nieuw, {1} bijgewerkt' $nNieuw ($rijen.Count - $nNieuw)) + $(if ($r.Proef) { '  ·  ' + (T 'proef: er is niets gewijzigd in Exact') })
  $script:KlantToon = @{ Rijen = $rijen; Titel = $titel; Sub = $sub }
  Show-Detail $titel $sub (ConvertTo-Tabel $rijen @('Wat', 'Klant', 'Naam', 'Adres', 'Postcode', 'Gemeente', 'Land', 'Btw', 'Dealer', 'Bestand')) -Enkel -Afdruk {
    $t = $script:KlantToon; $doc = New-AfdrukDoc $t.Titel @($t.Sub)
    $lijst = New-Object Collections.Generic.List[object]
    foreach ($x in $t.Rijen) { $lijst.Add(@($x.Wat, $x.Klant, $x.Naam, $x.Adres, "$($x.Postcode) $($x.Gemeente)".Trim(), $x.Land, $x.Btw)) }
    Add-AfdrukTabel $doc @(@((T 'Wat'), 1.3, $false), @((T 'Klant'), 1.3, $false), @((T 'Naam'), 4, $false), @((T 'Adres'), 4, $false), @((T 'Gemeente'), 3, $false), @((T 'Land'), 0.8, $false), @((T 'Btw'), 2.2, $false)) $lijst; $doc
  }
}
function Show-ProefBoekingen {
  $p = $script:LaatsteResultaat.Res.ProefBestand
  $script:ProefLijst = @(Get-Content $p -Raw -Encoding UTF8 | ConvertFrom-Json)
  $rij = foreach ($b in $script:ProefLijst) { [pscustomobject]@{ Soort = (T $b.Soort); Boeking = $b.Sleutel; Datum = $b.Datum; Dagboek = $b.Dagboek; Dealer = $b.Dealer; Administratie = $b.Administratie; Bestand = $b.Bestand } }
  Show-Detail (T 'Proefboekingen') (T '{0} boeking(en) zoals ze naar Exact zouden gaan (er is niets verstuurd). Klik op een boeking voor de inhoud.' $script:ProefLijst.Count) (ConvertTo-Tabel $rij @('Soort', 'Boeking', 'Datum', 'Dagboek', 'Dealer', 'Administratie', 'Bestand')) {
    param($i, $g2, $tx)
    $tx.Text = $script:ProefLijst[$i].Body | ConvertTo-Json -Depth 8
  } -Tekst
}

# ================================================================= bestand bewerken (enkel als het in de instellingen aanstaat)
# Leest de aanpasbare velden via eol_koppeling.ps1 -Bewerk, toont ze in aanpasbare tabellen en stuurt enkel de gewijzigde
# velden (met de oude waarde) terug via -Wijzigingen. De koppeling controleert, bewaart het origineel en logt elke wijziging.
$BewerkXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="1280" Height="780" Background="#F6F7FA" FontFamily="Segoe UI" WindowStartupLocation="CenterOwner" UseLayoutRounding="True">
 <Window.Resources><!--STIJL--></Window.Resources>
 <DockPanel>
  <Border DockPanel.Dock="Top" Background="#1F2D6C" Padding="20,12">
   <StackPanel><TextBlock x:Name="t1" Foreground="White" FontSize="17" FontWeight="SemiBold"/><TextBlock x:Name="t2" Foreground="#C9CFE6" FontSize="12" TextWrapping="Wrap"/></StackPanel>
  </Border>
  <Border DockPanel.Dock="Top" Height="3" Background="#DCB53F"/>
  <Border DockPanel.Dock="Bottom" Background="White" BorderBrush="#E2E5EE" BorderThickness="0,1,0,0" Padding="16,10">
   <DockPanel>
    <Button x:Name="bBewaar" DockPanel.Dock="Right" Style="{StaticResource Primair}" Margin="8,0,0,0"><StackPanel Orientation="Horizontal"><TextBlock Style="{StaticResource Ico}" Text="&#xE74E;"/><TextBlock Text="Wijzigingen bewaren"/></StackPanel></Button>
    <Button x:Name="bSluit" DockPanel.Dock="Right" Style="{StaticResource Knop}" Content="Sluiten" Margin="0"/>
    <TextBlock x:Name="tWijz" VerticalAlignment="Center" Foreground="#5C6379" FontSize="13"/>
   </DockPanel>
  </Border>
  <Grid Margin="16">
   <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition x:Name="rTussen" Height="10"/><RowDefinition x:Name="rOnder" Height="*"/></Grid.RowDefinitions>
   <Border Background="#FBF3DD" BorderBrush="#DCB53F" BorderThickness="1" CornerRadius="6" Padding="12,8" Margin="0,0,0,10">
    <TextBlock x:Name="tInfo" TextWrapping="Wrap" Foreground="#6B4E00"/>
   </Border>
   <Border Grid.Row="1" Style="{StaticResource Kaart}" Padding="0" Margin="0"><DataGrid x:Name="g1" AutoGenerateColumns="True" IsReadOnly="False" SelectionMode="Single" CanUserAddRows="False" CanUserDeleteRows="False"/></Border>
   <GridSplitter Grid.Row="2" HorizontalAlignment="Stretch" Background="Transparent" ResizeDirection="Rows"/>
   <Border Grid.Row="3" x:Name="onder" Style="{StaticResource Kaart}" Padding="0" Margin="0"><DataGrid x:Name="g2" AutoGenerateColumns="True" IsReadOnly="False" SelectionMode="Single" CanUserAddRows="False" CanUserDeleteRows="False"/></Border>
  </Grid>
 </DockPanel>
</Window>
'@
$script:BewerkBedrag = 'Bedrag', 'BtwBasis', 'BtwBedrag'
$script:BewerkVast = 'nrI', 'nrT', 'nrL', 'Code', 'Boekstuk', 'Soort', 'Lijn', 'Controle'   # niet aanpasbaar
$script:BewerkVerborgen = 'nrI', 'nrT', 'nrL'
$script:BewerkKoppen = @{ KdOmschrijving = 'Omschrijving kostendrager'; BtwBasis = 'Btw-basis'; BtwBedrag = 'Btw-bedrag' }
# bedragen: in het bestand 81.65, op het scherm 81,65 (nl/fr); wat de gebruiker typt -> 81.65 of $null (ongeldig)
function Format-BewerkBedrag([string]$s) { if (-not "$s".Trim()) { '' } elseif ($script:Taal -eq 'en') { $s } else { $s.Replace('.', ',') } }
function ConvertFrom-BewerkBedrag([string]$s) {
  $s = "$s".Trim() -replace '[\s €]', ''
  if (-not $s) { return '' }
  $p = $s.LastIndexOfAny([char[]]',.')
  if ($p -ge 0) { $s = ($s.Substring(0, $p) -replace '[.,]', '') + '.' + $s.Substring($p + 1) }
  $d = [decimal]0
  if (-not [decimal]::TryParse($s, [Globalization.NumberStyles]::AllowLeadingSign -bor [Globalization.NumberStyles]::AllowDecimalPoint, [Globalization.CultureInfo]::InvariantCulture, [ref]$d)) { return $null }
  if ($d -ne [math]::Round($d, 2)) { return $null }   # meer dan 2 decimalen: wellicht een duizendtal-punt, liever weigeren
  $d.ToString('0.00', [Globalization.CultureInfo]::InvariantCulture)
}
function New-BewerkTabel([string[]]$kolommen, $rijen) {
  $dt = New-Object Data.DataTable
  foreach ($k in $kolommen) { [void]$dt.Columns.Add($k) }
  foreach ($x in @($rijen)) {
    $row = $dt.NewRow()
    foreach ($k in $kolommen) { $v = $x.$k; $row[$k] = if ($null -eq $v) { '' } elseif ($script:BewerkBedrag -contains $k) { Format-BewerkBedrag "$v" } else { "$v" } }
    $dt.Rows.Add($row)
  }
  $dt.AcceptChanges(); , $dt
}
function Get-BewerkWijzigingen {
  $b = $script:Bew; $lijst = New-Object Collections.ArrayList; $fouten = @()
  foreach ($set in $b.Sets) {
    foreach ($row in $set.Tabel.Rows) {
      if ($row.RowState -ne 'Modified') { continue }
      foreach ($col in $set.Tabel.Columns) {
        $k = $col.ColumnName; if ($script:BewerkVast -contains $k) { continue }
        $oud = "$($row[$k, [Data.DataRowVersion]::Original])"; $nieuw = "$($row[$k])".Trim()
        if ($oud.Trim() -ceq $nieuw) { continue }
        $tI = if ($set.Soort -eq 'Regel') { [int]$row['nrT'] } else { [int]$row['nrI'] }
        $lI = if ($set.Soort -eq 'Regel') { [int]$row['nrL'] } else { -1 }
        $wie = switch ($set.Soort) { 'ACC' { T 'Klant {0}' $row['Code'] } 'Kop' { T 'Boekstuk {0}' $row['Boekstuk'] } default { T 'Boekstuk {0}, lijn {1}' $b.Boekstuk["$tI"] $row['Lijn'] } }
        $toonOud = $oud; $toonNieuw = $nieuw
        if ($script:BewerkBedrag -contains $k) {
          $nn = ConvertFrom-BewerkBedrag $nieuw
          if ($null -eq $nn) { $fouten += "$wie, $(T $k): '$nieuw'"; continue }
          $oud = ConvertFrom-BewerkBedrag $oud
          if ($oud -eq $nn) { continue }
          $nieuw = $nn; $toonNieuw = Format-BewerkBedrag $nn
        }
        [void]$lijst.Add([pscustomobject]@{ T = $tI; L = $lI; Veld = $k; Oud = $oud; Nieuw = $nieuw; Tekst = "$wie · $(T $k): '$toonOud' → '$toonNieuw'" })
      }
    }
  }
  [pscustomobject]@{ Lijst = @($lijst); Fouten = @($fouten) }
}
function Update-BewerkTeller {
  $w = Get-BewerkWijzigingen; $n = $w.Lijst.Count + $w.Fouten.Count
  $script:Bew.Venster.FindName('tWijz').Text = if ($n) { T '{0} wijziging(en), nog niet bewaard' $n } else { T 'Nog geen wijzigingen. Dubbelklik op een veld (of F2) om het aan te passen.' }
}
function Show-Bewerk {
  $r = $C.dgBestanden.SelectedItem
  if (-not $r) { $r = @($script:Rijen | Where-Object { $_.Kies }) | Select-Object -First 1 }
  if (-not $r) { Show-Melding 'Selecteer eerst een bestand in de lijst.'; return }
  $script:BewerkRij = $r
  Start-Eol "-Lijst -Toon $(Quote $r.Bestand) -Bewerk" {
    param($json, $code, $err)
    $j = $json | Select-Object -Last 1
    if (-not $j -or $j.Fout) { Show-Melding "$(T 'Kon het bestand niet lezen.')`n`n$(if ($j) { Convert-EolTekst $j.Fout } else { $err })" 'Bestand bewerken' 'Warning'; return }
    Open-Bewerker $j $script:BewerkRij
  } (T '{0} openen om te bewerken' $r.Bestand)
}
function Open-Bewerker($j, $r) {
  $d = New-Venster $BewerkXaml; $d.Owner = $W; $d.Title = $r.Bestand
  $g1 = $d.FindName('g1'); $g2 = $d.FindName('g2')
  $d.FindName('t1').Text = T 'Bewerken: {0}' $r.Bestand
  $d.FindName('tInfo').Text = T 'Je past het bestand op de GDS-share aan voor het naar Exact gaat. Het origineel blijft bewaard in archief\bewerkt en elke wijziging komt met je naam in logs\bewerkingen.log. Grijze kolommen kan je niet aanpassen.'
  $script:Bew = @{ Venster = $d; Bestand = $r.Bestand; Bewaard = $false; Sets = @(); Boekstuk = @{} }
  $opKolom = {
    param($s, $e)
    $n = "$($e.PropertyName)"
    if ($script:BewerkVerborgen -contains $n) { $e.Cancel = $true; return }
    $e.Column.Header = T $(if ($script:BewerkKoppen[$n]) { $script:BewerkKoppen[$n] } else { $n })
    if ($script:BewerkVast -contains $n) {
      $e.Column.IsReadOnly = $true
      $st = New-Object Windows.Style ([Windows.Controls.DataGridCell]); $basis = $s.TryFindResource([Windows.Controls.DataGridCell]); if ($basis) { $st.BasedOn = $basis }; $st.Setters.Add((New-Object Windows.Setter ([Windows.Controls.Control]::ForegroundProperty), (Get-Kwast '#8188A0')))
      $e.Column.CellStyle = $st
    }
  }
  $g1.Add_AutoGeneratingColumn($opKolom); $g2.Add_AutoGeneratingColumn($opKolom)
  if ($j.Soort -eq 'ACC') {
    $t = New-BewerkTabel (@('nrI', 'Code') + @($j.Velden)) @($j.Klanten | Select-Object @{ n = 'nrI'; e = { $_.I } }, *)
    $script:Bew.Sets = @(@{ Tabel = $t; Soort = 'ACC' })
    $d.FindName('t2').Text = T 'Klanten (ACC) - dealer {0}, administratie {1} - {2} klant(en)' $r.Dealer $r.Administratie $t.Rows.Count
    $g1.ItemsSource = $t.DefaultView
    $d.FindName('rOnder').Height = '0'; $d.FindName('rTussen').Height = '0'; $d.FindName('onder').Visibility = 'Collapsed'
  } else {
    foreach ($b in @($j.Boekingen)) { $script:Bew.Boekstuk["$($b.I)"] = $b.Boekstuk }
    $kop = New-BewerkTabel (@('nrI', 'Boekstuk', 'Soort') + @($j.VeldenKop) + @('Controle')) @($j.Boekingen | Select-Object @{ n = 'nrI'; e = { $_.I } }, Boekstuk,
      @{ n = 'Soort'; e = { if ("$($_.Type)" -in '20', '21') { T 'Verkoop' } else { T 'Memoriaal' } } }, Datum, Dagboek, @{ n = 'Controle'; e = { if ($_.Controle) { "$(T 'LET OP:') $($_.Controle)" } else { 'OK' } } })
    $reg = New-BewerkTabel (@('nrT', 'nrL', 'Lijn') + @($j.VeldenRegel)) @(foreach ($b in @($j.Boekingen)) { foreach ($x in @($b.Regels)) { $x | Select-Object @{ n = 'nrT'; e = { $b.I } }, @{ n = 'nrL'; e = { $_.L } }, * } })
    $script:Bew.Sets = @(@{ Tabel = $kop; Soort = 'Kop' }, @{ Tabel = $reg; Soort = 'Regel' })
    $fout = @($j.Boekingen | Where-Object { $_.Controle }).Count
    $d.FindName('t2').Text = (T 'Boekingen (MUT) - dealer {0}, administratie {1} - {2} boeking(en)' $r.Dealer $r.Administratie @($j.Boekingen).Count) + $(if ($fout) { ', ' + (T '{0} met een probleem' $fout) }) + '. ' + (T 'Klik op een boeking voor de regels.')
    $g1.ItemsSource = $kop.DefaultView
    $script:Bew.Regels = $reg.DefaultView; $script:Bew.Regels.RowFilter = 'nrT = ''-1'''; $g2.ItemsSource = $script:Bew.Regels
    $g1.Add_SelectionChanged({ $rv = $this.SelectedItem; if ($rv -is [Data.DataRowView]) { $script:Bew.Regels.RowFilter = "nrT = '$($rv['nrI'])'" } })
    if ($kop.Rows.Count) { $g1.SelectedIndex = 0 }
  }
  foreach ($s in $script:Bew.Sets) { $s.Tabel.add_RowChanged({ Update-BewerkTeller }) }
  Update-BewerkTeller
  $d.FindName('bSluit').Add_Click({ $script:Bew.Venster.Close() })
  $d.FindName('bBewaar').Add_Click({ Invoke-Veilig { Save-Bewerk } })
  $d.Add_Closing({
    param($s, $e)
    if ($script:Bew.Bewaard -or $script:Bew.Test) { return }
    $g = $s.FindName('g1'); [void]$g.CommitEdit('Row', $true); $g = $s.FindName('g2'); [void]$g.CommitEdit('Row', $true)
    $w = Get-BewerkWijzigingen
    if (($w.Lijst.Count + $w.Fouten.Count) -and -not (Show-Dialoog -Titel 'Bestand bewerken' -Kop 'Sluiten zonder te bewaren?' -Tekst (T 'Er zijn {0} wijziging(en) die nog niet bewaard zijn. Die gaan verloren.' ($w.Lijst.Count + $w.Fouten.Count)) -Soort Warning -Ja 'Sluiten zonder bewaren' -Nee 'Terug' -GeenStandaard)) { $e.Cancel = $true }
  })
  if ($Schermafdruk) { Save-BewerkTest $d; return }
  [void]$d.ShowDialog()
  if ($script:Bew.Bewaard) { Get-Bestanden }
}
function Save-Bewerk {
  $d = $script:Bew.Venster
  foreach ($n in 'g1', 'g2') { [void]$d.FindName($n).CommitEdit('Row', $true) }
  $w = Get-BewerkWijzigingen
  if ($w.Fouten.Count) { Show-Melding "$(T 'Niet alle bedragen zijn geldig (gebruik bv. 1234,56).')`n`n$($w.Fouten -join "`n")" 'Bestand bewerken' 'Warning'; return }
  if (-not $w.Lijst.Count) { Show-Melding 'Er is niets gewijzigd.' 'Bestand bewerken'; return }
  $tekst = (@($w.Lijst | Select-Object -First 12 | ForEach-Object Tekst) -join "`n") + $(if ($w.Lijst.Count -gt 12) { "`n" + (T '... en nog {0}' ($w.Lijst.Count - 12)) })
  if (-not (Show-Dialoog -Titel 'Bestand bewerken' -Kop (T '{0} wijziging(en) bewaren?' $w.Lijst.Count) -Tekst $tekst -Soort Question -Ja 'Bewaren' -Nee 'Annuleren' `
      -Voetnoot 'Het origineel blijft bewaard in archief\bewerkt; de wijzigingen komen met je naam in logs\bewerkingen.log.')) { return }
  $tmp = Join-Path $env:TEMP "eol_bewerk_$PID.json"; $uit = Join-Path $env:TEMP "eol_bewerk_$PID.out"
  [IO.File]::WriteAllText($tmp, (ConvertTo-Json -InputObject @($w.Lijst | Select-Object T, L, Veld, Oud, Nieuw) -Depth 3), (New-Object Text.UTF8Encoding $false))
  $d.Cursor = [Windows.Input.Cursors]::Wait
  try {
    $a = "-NoProfile -ExecutionPolicy Bypass -File `"$Koppeling`" -Lijst -Toon $(Quote $script:Bew.Bestand) -Wijzigingen `"$tmp`""
    $p = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList $a -WorkingDirectory $Scripts -WindowStyle Hidden -RedirectStandardOutput $uit -RedirectStandardError "$uit.err" -PassThru
    while (-not $p.HasExited) { $d.Dispatcher.Invoke([action] {}, [Windows.Threading.DispatcherPriority]::Background); Start-Sleep -Milliseconds 80 }
    $p.WaitForExit()
    # de doorgestuurde uitvoer kan nog even open staan: lezen met ReadWrite-delen, enkele pogingen
    $tekst = ''
    for ($i = 0; $i -lt 20; $i++) {
      try { $fs = New-Object IO.FileStream($uit, 'Open', 'Read', 'ReadWrite'); try { $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8); $tekst = $sr.ReadToEnd() } finally { $fs.Close() } }
      catch { $tekst = '' }
      if ($tekst -match '##JSON##') { break }; Start-Sleep -Milliseconds 150
    }
    $regels = @($tekst -split "`r?`n")
    $j = $regels | Where-Object { $_ -like '##JSON##*' } | Select-Object -Last 1 | ForEach-Object { $_.Substring(8) | ConvertFrom-Json }
  } finally { $d.Cursor = $null; Remove-Item $tmp, "$uit.err" -Force -ErrorAction SilentlyContinue }
  Add-Log "---- $((Get-Date).ToString('HH:mm:ss'))  $(T 'Bestand bewerken'): $($script:Bew.Bestand)`r`n$((@($regels | Where-Object { $_ -notlike '##JSON##*' } | ForEach-Object { Convert-EolTekst $_ }) -join "`r`n"))`r`n"
  Remove-Item $uit -Force -ErrorAction SilentlyContinue
  if (-not $j) { Show-Melding "$(T 'Bewaren mislukt.')`n`n$(T 'Geen antwoord van de koppeling.')" 'Bestand bewerken' 'Error'; return }
  if ($j.Fout) { Show-Melding "$(T 'Bewaren mislukt: er is niets gewijzigd.')`n`n$(Convert-EolTekst $j.Fout)" 'Bestand bewerken' 'Error'; return }
  if (-not $j.Ok) { Show-Melding "$(T 'Niet bewaard: deze boeking(en) kloppen dan niet meer.')`n`n$(@($j.Problemen) -join "`n")`n`n$(T 'Pas ook de andere regels aan zodat de boeking weer in evenwicht is, en bewaar opnieuw.')" 'Bestand bewerken' 'Warning'; return }
  $script:Bew.Bewaard = $true
  Set-Voet (T '{0}: {1} wijziging(en) bewaard.' $script:Bew.Bestand $j.Aantal)
  $d.Close()
}
function Save-BewerkTest($d) {   # testmodus: een veld aanpassen, venster als PNG, eventueel bewaren (EOL_GUI_TEST=bewerkbewaar)
  $script:Bew.Test = $true
  $d.WindowStartupLocation = 'Manual'; $d.Left = -3000; $d.Top = 0; $d.ShowActivated = $false; $d.Show(); $d.UpdateLayout()
  $set = $script:Bew.Sets[-1]; $row = $set.Tabel.Rows[0]
  if ($set.Soort -eq 'Regel') { $row['GL'] = "$($row['GL'])9"; $row['Omschrijving'] = "$($row['Omschrijving']) (aangepast)" } else { $row['Name'] = "$($row['Name']) (aangepast)" }
  $d.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
  $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap([int]$d.ActualWidth, [int]$d.ActualHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
  $bmp.Render($d); $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
  $fs = [IO.File]::Create(($Schermafdruk -replace '\.png$', '-bewerk.png')); $enc.Save($fs); $fs.Close()
  if ($env:EOL_GUI_TEST -match 'bewerkbewaar') { $script:DlgSchermafdruk = $Schermafdruk -replace '\.png$', '-dlg{0}.png'; $script:DlgNr = 0; Save-Bewerk }
  $d.Close()
}

# ================================================================= logboek
function Update-Logs {
  $C.lstLogs.Items.Clear()
  $map = Join-Path $Root 'logs'
  if (Test-Path $map) {
    foreach ($f in @(Get-ChildItem $map -Filter 'eol-*.log' | Sort-Object LastWriteTime -Descending | Select-Object -First 200)) {
      $it = New-Object Windows.Controls.ListBoxItem
      $it.Content = "$($f.LastWriteTime.ToString('dd-MM-yyyy HH:mm'))   $(if ($f.Name -match 'proef') { T 'proef' } else { '' })"
      $it.Tag = $f.FullName; $it.Padding = '8,5'
      [void]$C.lstLogs.Items.Add($it)
    }
  }
}

# ================================================================= Exact aanmelden
function Open-ExactAanmelding {
  Save-Instellingen -Stil
  $cfg = $script:Cfg
  if (-not $cfg.EolClientId) { throw (T 'Vul eerst de Client ID in (2).') }
  $k = Get-ExactKluis; if (-not ($k -and $k.ClientSecret)) { throw (T 'Vul eerst het client secret in (2).') }
  $url = "$($cfg.EolUrl)/api/oauth2/auth?client_id=$([uri]::EscapeDataString($cfg.EolClientId))&redirect_uri=$([uri]::EscapeDataString($cfg.EolRedirectUri))&response_type=code&force_login=1"
  Start-Process $url
  Set-Voet (T 'Meld aan in de browser, sta de app toe en plak daarna de adresregel van de Volvo-pagina.')
}
function Invoke-Koppelen {
  $code = $C.txtCode.Text.Trim()
  if ($code -notmatch 'code=' -and $code -notmatch '^[^\s/?&=]{30,}$') { throw (T 'Plak de volledige adresregel van de Volvo-pagina (met ?code=...).') }
  Save-Instellingen -Stil
  Start-Eol "-SetupCode $(Quote $code)" {
    param($json, $code, $err)
    $j = $json | Where-Object { $_.PSObject.Properties['Administraties'] } | Select-Object -Last 1
    if (-not $j) { Show-Melding "$(T 'Koppelen mislukt.')`n`n$err`n`n$(T 'De code is maar enkele minuten geldig en maar één keer bruikbaar: begin opnieuw bij a.')" 'Exact' 'Warning'; return }
    $C.txtCode.Clear()
    Set-AdminLijst $j
    Show-Melding "$(T 'Gekoppeld met Exact als {0} ({1}).' $j.Naam $j.Gebruiker)`n$(T '{0} administratie(s) beschikbaar.' @($j.Administraties).Count)" 'Exact'
  } 'Koppelen met Exact'
}
function Set-AdminLijst($j) {
  $h = @{}; if (Test-Path $InstBestand) { $o = Import-PowerShellDataFile $InstBestand; foreach ($k in $o.Keys) { $h[$k] = $o[$k] } }
  $namen = @{}; foreach ($a in @($j.Administraties)) { $namen["$($a.Code)"] = "$($a.Naam)" }
  $h.GuiAdminNamen = $namen; $h.GuiExactGebruiker = "$($j.Naam)"
  Save-InstellingenBestand $h
  Update-AdminKeuze
  foreach ($r in $script:Dealers) { $r.Naam = Get-AdminNaam "$($r.Administratie)" }
  Update-Status
}

# ================================================================= resultaat kopiëren
function Copy-Resultaat {
  $r = $script:LaatsteResultaat; if (-not $r) { return }
  $sb = New-Object Text.StringBuilder
  [void]$sb.AppendLine("$(T 'Exact Online-koppeling') - $Klant - $($r.Tijd.ToString('dd-MM-yyyy HH:mm')) - $env:COMPUTERNAME")
  [void]$sb.AppendLine($(if ($r.Proef) { T 'Proef (er is niets gewijzigd in Exact)' } else { T 'Verwerking naar Exact Online' }))
  [void]$sb.AppendLine('')
  [void]$sb.AppendLine($C.txtResultaat.Text)
  if ($r.PSObject.Properties['Duur'] -and $r.Duur) { [void]$sb.AppendLine("$(T 'Duur:') $($r.Duur)") }
  if ($r.Res -and $r.Res.Bestanden) {
    [void]$sb.AppendLine(''); [void]$sb.AppendLine((T 'Bestanden:'))
    foreach ($b in @($r.Res.Bestanden)) { [void]$sb.AppendLine("  $($b.Bestand)  -  $(if ($b.Fouten) { T '{0} fout(en)' $b.Fouten } elseif ($r.Proef) { T 'proef OK' } else { T 'verwerkt' })") }
  }
  $nieuw = @(Get-NieuweKlanten $r.Res)
  if ($nieuw.Count) {
    [void]$sb.AppendLine(''); [void]$sb.AppendLine($(if ($r.Proef) { T '{0} nieuwe klant(en) zouden aangemaakt worden in Exact' $nieuw.Count } else { T '{0} nieuwe klant(en) aangemaakt in Exact' $nieuw.Count }) + ':')
    foreach ($k in $nieuw) { [void]$sb.AppendLine(("  $($k.Code)  $($k.Naam)  $(@($k.Postcode, $k.Gemeente, $k.Land) -join ' ')").TrimEnd()) }
  }
  if ($r.Fouten.Count) {
    [void]$sb.AppendLine(''); [void]$sb.AppendLine((T 'Fouten ({0}):' $r.Fouten.Count))
    $i = 0
    foreach ($f in $r.Fouten) {
      $i++; [void]$sb.AppendLine(''); [void]$sb.AppendLine("$i. $($f.Kop)")
      if ($f.Bestand) { [void]$sb.AppendLine("   $($f.Bestand)") }
      if ($f.Melding) { [void]$sb.AppendLine("   $(T 'Melding:') $($f.Melding)") }
      if ($f.Uitleg) { [void]$sb.AppendLine("   $(T 'Wat te doen:') $($f.Uitleg)") }
    }
  }
  if ($r.Res -and $r.Res.Log) { [void]$sb.AppendLine(''); [void]$sb.AppendLine("$(T 'Volledige log:') $($r.Res.Log)") }
  [Windows.Clipboard]::SetText($sb.ToString())
  $C.icoKopieer.Text = [string][char]0xE73E; $C.lblKopieer.Text = T 'Gekopieerd'
  $t = New-Object Windows.Threading.DispatcherTimer; $t.Interval = [TimeSpan]::FromSeconds(2)
  $t.Add_Tick({ $C.icoKopieer.Text = [string][char]0xE8C8; $C.lblKopieer.Text = T 'Kopiëren'; $this.Stop() }); $t.Start()
  Set-Voet (T 'Resultaat gekopieerd naar het klembord.')
}

# ================================================================= updates via GitHub
# Bij het opstarten wordt (op de achtergrond, max. 8 s) de laatste release van GitHub opgevraagd. Is die nieuwer dan
# scripts\versie.txt, dan wordt gevraagd of je wil bijwerken. Bijwerken = zip downloaden, SHA-256 nakijken, het
# programma sluiten, scripts\ vervangen (met backup in backup\) en opnieuw starten. klant.psd1, instellingen, logs en
# archief worden nooit aangeraakt. Uitzetten: UpdateUit = $true in klant.psd1; andere repo: UpdateRepo.
$VersieBestand = Join-Path $Scripts 'versie.txt'
$script:Versie = if (Test-Path $VersieBestand) { (Get-Content $VersieBestand -TotalCount 1).Trim() } else { '0.0.0' }
$UpdateRepo = if ($script:Cfg.UpdateRepo) { "$($script:Cfg.UpdateRepo)" } else { 'IT-Partner-BV/ITP-EOL-Koppeling' }
function ConvertTo-Versie([string]$v) { $v = ($v -replace '^[vV]', '').Trim(); try { [version]$v } catch { [version]'0.0.0' } }
function New-WebClient {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  $wc = New-Object Net.WebClient; $wc.Headers['User-Agent'] = "ITP-EOL-Koppeling/$($script:Versie)"; $wc.Headers['Accept'] = 'application/vnd.github+json'
  $wc.Encoding = [Text.Encoding]::UTF8; $wc.Proxy = [Net.WebRequest]::GetSystemWebProxy(); $wc.Proxy.Credentials = [Net.CredentialCache]::DefaultCredentials
  $wc
}
function Read-Release([string]$json) {
  $j = $json | ConvertFrom-Json
  $zip = @($j.assets | Where-Object { $_.name -like '*.zip' }) | Select-Object -First 1
  if (-not $zip) { throw (T 'De release op GitHub heeft geen zip-bestand.') }
  [pscustomobject]@{ Versie = ConvertTo-Versie $j.tag_name; Tag = $j.tag_name; Notities = "$($j.body)"; Url = $zip.browser_download_url; Naam = $zip.name
                     Sha256 = if ("$($zip.digest)" -match '^sha256:([0-9a-fA-F]{64})$') { $Matches[1].ToLower() } else { '' }; Datum = $j.published_at }
}
# Nieuwe versie gevonden: blijft zichtbaar (knop in de kop + voet), ook na 'Later'
function Show-NieuweVersie($rel) {
  $script:NieuweRelease = $rel
  $C.lblNieuweVersie.Text = T 'Versie {0} beschikbaar' $rel.Versie
  $C.btnNieuweVersie.Visibility = 'Visible'
  $C.lblVersie.Text = T 'Versie {0} (nieuwe versie {1} beschikbaar)' $script:Versie $rel.Versie
}
function Test-Update([switch]$Handmatig, [switch]$Stil) {
  # -Stil: periodieke controle terwijl het programma openstaat; enkel de knop tonen, geen vraag
  if ($script:Cfg.UpdateUit -and -not $Handmatig) { return }
  if ($script:UpdateTaak) { return }
  $url = "https://api.github.com/repos/$UpdateRepo/releases/latest"
  if ($Handmatig) { Set-Voet (T 'Zoeken naar een nieuwe versie ...') }
  try { $wc = New-WebClient; $script:UpdateTaak = $wc.DownloadStringTaskAsync($url) }
  catch { if ($Handmatig) { Show-Melding "$(T 'Kon niet controleren op updates.')`n`n$($_.Exception.Message)" 'Updates' 'Warning' }; return }
  $script:UpdateStart = Get-Date; $script:UpdateHandmatig = [bool]$Handmatig; $script:UpdateStil = [bool]$Stil
  $t = New-Object Windows.Threading.DispatcherTimer; $t.Interval = [TimeSpan]::FromMilliseconds(250)
  $t.Add_Tick({
    $taak = $script:UpdateTaak; $Handmatig = $script:UpdateHandmatig
    if (-not $taak.IsCompleted -and ((Get-Date) - $script:UpdateStart).TotalSeconds -lt 8) { return }
    $this.Stop(); $script:UpdateTaak = $null
    try {
      if (-not $taak.IsCompleted) { throw (T 'GitHub antwoordt niet (time-out).') }
      if ($taak.IsFaulted) { throw $taak.Exception.GetBaseException() }
      $rel = Read-Release $taak.Result
      if ($rel.Versie -gt (ConvertTo-Versie $script:Versie)) {
        Show-NieuweVersie $rel
        if ($Handmatig) { Set-Voet (T 'Klaar.') }
        if (-not $script:UpdateStil -and -not $script:Proc) { Invoke-UpdateVraag $rel }
      }
      elseif ($Handmatig) { Set-Voet (T 'Klaar.'); Show-Dialoog -Titel 'Updates' -Kop 'Je gebruikt de nieuwste versie' -Tekst (T 'Versie {0} is de meest recente versie.' $script:Versie) | Out-Null }
    } catch {
      $m = $_.Exception.Message; if ($m -match '\(404\)') { $m = T 'Er is nog geen versie gepubliceerd op GitHub.' }
      if ($Handmatig) { Set-Voet (T 'Klaar.'); Show-Melding "$(T 'Kon niet controleren op updates.')`n`n$m" 'Updates' 'Warning' }
    }
  })
  $t.Start()
}
function Invoke-UpdateVraag($rel) {
  # Release-notities mogen per taal een blok hebben ("## nl", "## fr", "## en"): dan enkel het blok van deze taal tonen
  $tekst = "$($rel.Notities)"
  $patroon = '(?ms)^##\s*{0}\s*$(.*?)(?=^##\s*\w\w\s*$|\z)'
  $blok = [regex]::Match($tekst, ($patroon -f $script:Taal))
  if (-not $blok.Success) { $blok = [regex]::Match($tekst, ($patroon -f 'nl')) }
  if ($blok.Success) { $tekst = $blok.Groups[1].Value }
  $notes = (($tekst -split "`r?`n" | Where-Object { $_.Trim() } | Select-Object -First 12) -join "`n").Trim()
  if (-not $notes) { $notes = T 'Verbeteringen en foutoplossingen.' }
  $ok = Show-Dialoog -Titel 'Nieuwe versie' -Soort Update -Kop (T 'Versie {0} is beschikbaar' $rel.Versie) `
    -Tekst "$(T 'Je gebruikt versie {0}.' $script:Versie)`n`n$(T 'Wat is er nieuw:')`n$notes" `
    -Voetnoot 'Het programma sluit even af en start daarna vanzelf opnieuw. Je instellingen, de Exact-koppeling en het logboek blijven behouden.' `
    -Ja 'Nu bijwerken' -Nee 'Later'
  if ($ok) { Install-Update $rel }
}
function Install-Update($rel) {
  if ($script:Proc) { Show-Melding "$(T 'Er loopt nog een verwerking.')`n`n$(T 'Wacht tot ze klaar is en probeer dan opnieuw.')" 'Bijwerken' 'Warning'; return }
  Set-Voet (T 'Versie {0} downloaden ...' $rel.Versie); $W.Cursor = 'Wait'
  try {
    $map = Join-Path ([IO.Path]::GetTempPath()) "eol-update-$($rel.Versie)-$PID"
    Remove-Item -Recurse -Force $map -ErrorAction SilentlyContinue; New-Item -ItemType Directory -Force $map | Out-Null
    $zip = Join-Path $map $rel.Naam
    (New-WebClient).DownloadFile($rel.Url, $zip)
    if ($rel.Sha256) {
      $h = (Get-FileHash $zip -Algorithm SHA256).Hash.ToLower()
      if ($h -ne $rel.Sha256) { throw (T 'Het gedownloade bestand is niet in orde (controlegetal klopt niet). Er is niets gewijzigd.') }
    }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $uit = Join-Path $map 'uit'; [IO.Compression.ZipFile]::ExtractToDirectory($zip, $uit)
    $nieuw = Get-ChildItem $uit -Recurse -Filter 'eol_koppeling.ps1' | Select-Object -First 1
    if (-not $nieuw) { throw (T 'De download bevat het programma niet. Er is niets gewijzigd.') }
    $bron = Split-Path $nieuw.FullName -Parent
    $updater = Join-Path $map 'bijwerken.ps1'
    # liefst het updatescript uit de nieuwe versie, anders het huidige
    $upd = @((Join-Path $bron 'eol_update.ps1'), (Join-Path $Scripts 'eol_update.ps1')) | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $upd) { throw (T 'Het updatescript ontbreekt. Er is niets gewijzigd.') }
    Copy-Item $upd $updater
    $arg = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$updater`" -Bron `"$bron`" -Doel `"$Root`" -WachtOp $PID -Versie `"$($rel.Versie)`" -Vorige `"$($script:Versie)`""
    Start-Process (Join-Path $PSHOME 'powershell.exe') -ArgumentList $arg -WindowStyle Hidden
    $script:UpdateBezig = $true
    $W.Close()
  } catch { $W.Cursor = $null; Set-Voet (T 'Bijwerken mislukt.'); Show-Melding "$(T 'Bijwerken is niet gelukt.')`n`n$($_.Exception.Message)" 'Bijwerken' 'Error' }
}

# ================================================================= knoppen
$C.btnOphalen.Add_Click({ Invoke-Veilig { Get-Bestanden } })
$C.btnAlles.Add_Click({ foreach ($r in $script:Rijen) { if ($r.Kiesbaar) { $r.Kies = $true } } })
$C.btnNiets.Add_Click({ foreach ($r in $script:Rijen) { $r.Kies = $false } })
$C.btnBekijk.Add_Click({ Invoke-Veilig { Show-Inhoud } })
$C.btnBewerk.Add_Click({ Invoke-Veilig { Show-Bewerk } })
$C.dgBestanden.Add_MouseDoubleClick({ Invoke-Veilig { if ($C.dgBestanden.SelectedItem) { Show-Inhoud -Enkel } } })
$C.btnProef.Add_Click({ Invoke-Veilig { Start-Verwerking -Proef } })
$C.btnUpload.Add_Click({ Invoke-Veilig { Start-Verwerking } })
$C.btnStop.Add_Click({ Invoke-Veilig {
  if ($script:Proc -and (Show-Dialoog -Titel 'Verwerking stoppen' -Soort Warning -Kop 'De verwerking stoppen?' `
      -Tekst 'Wat al verwerkt is, blijft in Exact Online staan. Het bestand dat nu bezig is, blijft op de share en kan later opnieuw verwerkt worden; wat al verwerkt is, wordt dan overgeslagen.' `
      -Ja 'Stoppen' -Nee 'Verder laten lopen' -GeenStandaard)) {
    try { $script:Proc.Kill() } catch {}
  } } })
$C.btnMail.Add_Click({ Invoke-Veilig { Send-ResultaatMail } })
$C.btnKopieer.Add_Click({ Invoke-Veilig { Copy-Resultaat } })
$C.btnUpdate.Add_Click({ Invoke-Veilig { if ($script:NieuweRelease) { Invoke-UpdateVraag $script:NieuweRelease } else { Test-Update -Handmatig } } })
$C.btnNieuweVersie.Add_Click({ Invoke-Veilig { Invoke-UpdateVraag $script:NieuweRelease } })
# programma dat de hele dag openstaat: om de 4 uur stil controleren (enkel de knop in de kop, geen vraag)
$script:UpdateTimer = New-Object Windows.Threading.DispatcherTimer; $script:UpdateTimer.Interval = [TimeSpan]::FromHours(4)
$script:UpdateTimer.Add_Tick({ if (-not $script:NieuweRelease) { try { Test-Update -Stil } catch {} } }); $script:UpdateTimer.Start()
$C.btnProefBekijk.Add_Click({ Invoke-Veilig { Show-ProefBoekingen } })
$C.btnNieuwBekijk.Add_Click({ Invoke-Veilig { Show-KlantenLijst } })
$C.btnLogOpen.Add_Click({ Invoke-Veilig { Start-Process notepad.exe -ArgumentList (Quote (Get-EolLogVertaald $script:LaatsteResultaat.Res.Log)) } })
function Show-ShareInstelling {
  $C.tabs.SelectedItem = $C.tabInstellingen
  # cursor in het eerste veld dat nog ingevuld moet worden
  $script:FocusVeld = @(Get-ShareOntbreekt | Where-Object { -not ($_.Veld -ne 'pwdShare' -and $C[$_.Veld].Text) })[0].Veld
  if ($script:FocusVeld) { [void]$W.Dispatcher.BeginInvoke([action] { $f = $C[$script:FocusVeld]; [void]$f.Focus(); $f.BringIntoView() }, [Windows.Threading.DispatcherPriority]::ContextIdle) }
  elseif ($C.bnrDealerHint.Visibility -eq 'Visible') { [void]$W.Dispatcher.BeginInvoke([action] { $C.bnrDealerHint.BringIntoView() }, [Windows.Threading.DispatcherPriority]::ContextIdle) }
}
$C.btnNaarInst.Add_Click({ Show-ShareInstelling })
# share ingevuld en map nog leeg: GDS zet de bestanden voor Exact in de submap EOL
$C.txtShare.Add_LostFocus({ $s = $C.txtShare.Text.Trim().TrimEnd('\'); if ($s -and -not $C.txtEolMap.Text.Trim()) { $C.txtEolMap.Text = "$s\EOL" } })

$C.btnBewaar.Add_Click({ Invoke-Veilig {
  Save-Instellingen
  # opgehaalde bestanden opnieuw inlezen, zodat 'Dealer niet ingesteld' meteen verdwijnt
  if ($script:Rijen.Count -and -not $script:Proc) { Get-Bestanden }
} })
$C.btnHulpAppVraag.Add_Click({ Invoke-Veilig { Show-Handleiding 'exact-app' } })
# Share-wachtwoord tonen/verbergen (oogje). Getoond = het net getypte wachtwoord, anders het bewaarde (DPAPI: enkel leesbaar
# voor deze Windows-gebruiker, die het ook zo al kan ontsleutelen). Getypt in het zichtbare veld gaat naar pwdShare;
# gelijk aan het bewaarde = pwdShare leeg laten (= niet wijzigen).
$script:PwBewaard = $null; $script:PwSync = $true
function Set-SharePwZicht([bool]$zicht) {
  $script:PwSync = $false
  if ($zicht) {
    $script:PwBewaard = $null; $txt = ''
    if ($C.pwdShare.Password) { $txt = $C.pwdShare.Password }
    elseif (Test-Path $ShareKluis) { try { $txt = (Import-Clixml $ShareKluis).GetNetworkCredential().Password; $script:PwBewaard = $txt } catch {} }
    $C.txtSharePw.Text = $txt; $C.pwdShare.Visibility = 'Collapsed'; $C.txtSharePw.Visibility = 'Visible'
    $C.icoSharePwOog.Text = [string][char]0xED1A; $C.btnSharePwOog.ToolTip = T 'Wachtwoord verbergen'
  } else {
    $C.txtSharePw.Text = ''; $script:PwBewaard = $null; $C.txtSharePw.Visibility = 'Collapsed'; $C.pwdShare.Visibility = 'Visible'
    $C.icoSharePwOog.Text = [string][char]0xE7B3; $C.btnSharePwOog.ToolTip = T 'Wachtwoord tonen'
  }
  $script:PwSync = $true; Update-PwStippen
}
$C.txtSharePw.Add_TextChanged({
  if (-not $script:PwSync) { return }
  if ($null -ne $script:PwBewaard -and $C.txtSharePw.Text -ceq $script:PwBewaard) { $C.pwdShare.Clear() } else { $C.pwdShare.Password = $C.txtSharePw.Text }
})
# Iets bewaard maar het veld leeg = 5 bolletjes tonen (enkel als bewijs dat er ooit iets ingevuld is, niet het echte
# wachtwoord/secret). Verdwijnt zodra er getypt wordt; leeg laten = bewaarde waarde blijft.
function Update-PwStippen {
  $k = Get-ExactKluis
  $C.stipSecret.Visibility = if ($k -and $k.ClientSecret -and -not $C.pwdSecret.SecurePassword.Length) { 'Visible' } else { 'Collapsed' }
  $C.stipShare.Visibility = if ((Test-Path $ShareKluis) -and -not $C.pwdShare.SecurePassword.Length -and $C.pwdShare.Visibility -eq 'Visible') { 'Visible' } else { 'Collapsed' }
}
$C.pwdSecret.Add_PasswordChanged({ Update-PwStippen })
$C.pwdShare.Add_PasswordChanged({ Update-PwStippen })
$C.btnSharePwOog.Add_Click({ Invoke-Veilig { Set-SharePwZicht ($C.txtSharePw.Visibility -ne 'Visible') } })
$C.btnShareTest.Add_Click({ Invoke-Veilig { Save-Instellingen; $C.tabs.SelectedItem = $C.tabVerwerken; Get-Bestanden } })
$C.btnAanmelden.Add_Click({ Invoke-Veilig { Open-ExactAanmelding } })
$C.btnKoppel.Add_Click({ Invoke-Veilig { Invoke-Koppelen } })
$C.btnAdmins.Add_Click({ Invoke-Veilig {
  Save-Instellingen -Stil
  Start-Eol '-Administraties -Json' {
    param($json, $code, $err)
    $f = $json | Where-Object { $_.PSObject.Properties['Fout'] } | Select-Object -Last 1
    if ($f) {
      Update-Status
      $txt = "$(Convert-EolTekst $f.Fout)" + $(if ($f.Uitleg -and $f.Fout -notmatch 'niet meer geldig') { "`n`n$(T 'Wat te doen:') $($f.Uitleg)" })
      if (Show-Dialoog -Titel 'Exact' -Soort Warning -Kop 'Administraties ophalen mislukt.' -Tekst $txt -Ja 'Naar aanmelden (3)' -Nee 'Sluiten') { $C.tabs.SelectedItem = $C.tabInstellingen; [void]$W.Dispatcher.BeginInvoke([action] { $C.btnAanmelden.BringIntoView() }, [Windows.Threading.DispatcherPriority]::ContextIdle) }
      return
    }
    $j = $json | Where-Object { $_.PSObject.Properties['Administraties'] } | Select-Object -Last 1
    if (-not $j) { Show-Melding "$(T 'Administraties ophalen mislukt.')`n`n$err" 'Exact' 'Warning'; return }
    Set-AdminLijst $j
  } 'Administraties ophalen' } })
$C.btnDealerPlus.Add_Click({ $r = New-Object EolDealerRij; $r.Dealer = ''; $r.Administratie = ''; $script:Dealers.Add($r); $C.dgDealers.SelectedItem = $r })
$C.btnDealerMin.Add_Click({ $r = $C.dgDealers.SelectedItem; if ($r -is [EolDealerRij]) { [void]$script:Dealers.Remove($r) } })
$C.btnTestmail.Add_Click({ Invoke-Veilig {
  Save-Instellingen -Stil
  $f = New-Object EolFout; $f.Kop = T 'Klant {0}' '000000 VOORBEELD'; $f.Bestand = "ACC_000000_01_TEST.xml  ·  $(T 'administratie {0}' 0)"; $f.Melding = T 'Dit is een testmail: er is niets misgelopen.'; $f.Uitleg = T 'Niets te doen.'
  $r = [pscustomobject]@{ Res = $null; Ok = 0; MetFout = 0; Fouten = @($f); Tijd = Get-Date }
  Send-OutlookMail $script:Cfg.GuiMailAan $script:Cfg.GuiMailCc "[$Klant] $(T 'Exact Online-koppeling'): $(T 'testmail')" (New-ResultaatHtml $r) @() ([bool]$script:Cfg.GuiMailToon)
  Set-Voet (T 'Testmail klaargezet/verstuurd via Outlook.')
} })
$C.btnLogsVernieuw.Add_Click({ Update-Logs })
$C.btnLogsMap.Add_Click({ Start-Process explorer.exe -ArgumentList (Quote (Join-Path $Root 'logs')) })
$C.btnRegister.Add_Click({ Invoke-Veilig { $p = Join-Path $Root 'archief\eol_geboekt.csv'; if (Test-Path $p) { Start-Process $p } else { Show-Melding 'Nog niets geboekt.' } } })
$C.lstLogs.Add_SelectionChanged({ $it = $C.lstLogs.SelectedItem; if ($it) { try { $C.txtLogInhoud.Text = [IO.File]::ReadAllText((Get-EolLogVertaald $it.Tag), [Text.Encoding]::UTF8) } catch { $C.txtLogInhoud.Text = $_.Exception.Message } } })   # in de taal van het programma; het bestand zelf blijft Nederlands
$C.tabs.Add_SelectionChanged({ if ($_.OriginalSource -eq $C.tabs -and $C.tabs.SelectedItem -eq $C.tabLogboek) { Update-Logs } })
$W.Add_Closing({
  if ($script:Proc -and -not $script:UpdateBezig) {
    if (-not (Show-Dialoog -Titel 'Afsluiten' -Soort Warning -Kop 'Er loopt nog een verwerking' -Tekst 'Als je het programma nu sluit, wordt de verwerking gestopt. Wat al verwerkt is, blijft in Exact Online staan.' -Ja 'Toch afsluiten' -Nee 'Annuleren' -GeenStandaard)) { $_.Cancel = $true; return }
    try { $script:Proc.Kill() } catch {}
  }
})

# ================================================================= AIM-rapport (Volvo)
# eol_koppeling.ps1 -AimJaren (boekjaren/periodes) en -Aim (bestand maken). Instellingen per administratie in
# eol_instellingen.psd1: AimAdmins = @{ '<divisie>' = @{ BMCode; INI; CLA; CON; Sleutel; Munt } }, AimMap = map.
$script:AimJaren = @{}   # divisie -> boekjaren (uit -AimJaren), enkel voor deze sessie
$script:AimLaatste = $null
function ConvertFrom-AimDatum([string]$s) { [datetime]::ParseExact($s, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) }
function Get-AimInstel([string]$div) { $a = $script:Cfg.AimAdmins; if ($a -is [hashtable] -and $a[$div] -is [hashtable]) { $a[$div] } else { @{} } }
function New-AimKeuze([string]$code, [string]$tekst) { $a = New-Object EolAdmin; $a.Code = $code; $a.Tekst = $tekst; $a }
function Show-AimAdmins {
  $paren = @(Get-DealerParen)
  $codes = @(@($paren | ForEach-Object { "$($_.Divisie)" }) + @(if ($script:Cfg.AimAdmins -is [hashtable]) { $script:Cfg.AimAdmins.Keys }) | Where-Object { $_ -and $_ -ne '0' } | Sort-Object -Unique)
  $lijst = foreach ($code in $codes) {
    $dl = @($paren | Where-Object { "$($_.Divisie)" -eq $code } | ForEach-Object { $_.Dealer })
    New-AimKeuze $code ("$code   $(Get-AdminNaam $code)".TrimEnd() + $(if ($dl.Count) { "   (dealer $($dl -join ', '))" }))
  }
  $oud = "$($C.cmbAimAdmin.SelectedValue)"
  $C.cmbAimAdmin.ItemsSource = @($lijst)
  $kies = @($oud, "$($script:Cfg.AimLaatste)") | Where-Object { $_ -and $codes -contains $_ } | Select-Object -First 1
  $i = if ($kies) { [array]::IndexOf([string[]]$codes, [string]$kies) } else { 0 }   # via de index: SelectedValue direct na ItemsSource gaf geen SelectionChanged met de juiste waarde
  if ($codes.Count) { if ($C.cmbAimAdmin.SelectedIndex -eq $i) { Show-AimInstel $codes[$i]; Show-AimJaren $codes[$i] } else { $C.cmbAimAdmin.SelectedIndex = $i } }
  if (-not $C.txtAimMap.Text) { $C.txtAimMap.Text = if ($script:Cfg.AimMap) { "$($script:Cfg.AimMap)" } else { Join-Path $Root 'AIM' } }
}
function Show-AimInstel([string]$div) {
  $i = Get-AimInstel $div
  $C.txtAimBM.Text = "$($i.BMCode)"; $C.txtAimINI.Text = "$($i.INI)"; $C.txtAimCLA.Text = "$($i.CLA)"; $C.txtAimCON.Text = "$($i.CON)"
  $C.txtAimSleutel.Text = if ("$($i.Sleutel)") { "$($i.Sleutel)" } else { '12' }
  $C.txtAimMunt.Text = if ("$($i.Munt)") { "$($i.Munt)" } else { 'EUR' }
  $C.lblAimBewaard.Text = ''
}
function Save-AimInstel([switch]$Stil) {
  $div = "$($C.cmbAimAdmin.SelectedValue)"; if (-not $div) { throw (T 'Kies eerst een Exact-administratie.') }
  $bm = $C.txtAimBM.Text.Trim().ToUpper()
  $sl = $C.txtAimSleutel.Text.Trim(); if ($sl -and $sl -notmatch '^\d{1,3}$') { throw (T "Sleutellengte '{0}' is geen getal (meestal 12)." $sl) }
  $h = @{}; if (Test-Path $InstBestand) { $o = Import-PowerShellDataFile $InstBestand; foreach ($k in $o.Keys) { $h[$k] = $o[$k] } }
  $a = @{}; if ($h.AimAdmins -is [hashtable]) { foreach ($k in $h.AimAdmins.Keys) { $a["$k"] = $h.AimAdmins[$k] } }
  $a[$div] = @{ BMCode = $bm; INI = $C.txtAimINI.Text.Trim(); CLA = $C.txtAimCLA.Text.Trim(); CON = $C.txtAimCON.Text.Trim()
    Sleutel = $(if ($sl) { $sl } else { '12' }); Munt = $(if ($C.txtAimMunt.Text.Trim()) { $C.txtAimMunt.Text.Trim().ToUpper() } else { 'EUR' }) }
  $h.AimAdmins = $a; $h.AimLaatste = $div
  $map = $C.txtAimMap.Text.Trim().TrimEnd('\'); if ($map -and $map -ne (Join-Path $Root 'AIM')) { $h.AimMap = $map } elseif ($h.ContainsKey('AimMap')) { $h.Remove('AimMap') }
  Save-InstellingenBestand $h
  if (-not $Stil) { $C.lblAimBewaard.Text = '  ' + (T 'Opgeslagen om {0}' (Get-Date).ToString('HH:mm')) }
}
function Show-AimJaren([string]$div) {
  $jaren = @($script:AimJaren[$div])
  $C.cmbAimJaar.ItemsSource = @(foreach ($j in $jaren) { if ($j) { New-AimKeuze "$($j.Jaar)" ("$($j.Jaar)   ($((ConvertFrom-AimDatum $j.Van).ToString('MM-yy')) - $((ConvertFrom-AimDatum $j.Tot).ToString('MM-yy')))") } })
  if (-not $jaren.Count -or -not $jaren[0]) { $C.cmbAimVan.ItemsSource = $null; $C.cmbAimTot.ItemsSource = $null; return }
  # standaard: het boekjaar van de laatste afgesloten maand (jaren staan van nieuw naar oud)
  $ref = (Get-Date -Day 1).Date.AddDays(-1)
  $kies = @($jaren | Where-Object { (ConvertFrom-AimDatum $_.Van) -le $ref -and (ConvertFrom-AimDatum $_.Tot) -ge $ref })[0]
  if (-not $kies) { $kies = @($jaren | Where-Object { (ConvertFrom-AimDatum $_.Van) -le $ref })[0] }
  if (-not $kies) { $kies = $jaren[-1] }
 $C.cmbAimJaar.SelectedIndex = [array]::IndexOf(@($jaren | ForEach-Object { "$($_.Jaar)" }), "$($kies.Jaar)")
}
function Get-AimJaarSel { $div = "$($C.cmbAimAdmin.SelectedValue)"; $s = $C.cmbAimJaar.SelectedItem; if ($div -and $s) { @($script:AimJaren[$div] | Where-Object { "$($_.Jaar)" -eq $s.Code })[0] } }
function Show-AimPerioden {
  $j = Get-AimJaarSel; if (-not $j) { $C.cmbAimVan.ItemsSource = $null; $C.cmbAimTot.ItemsSource = $null; return }
  $ps = @($j.Perioden)
  $maak = { @(foreach ($p in $ps) { $pv = ConvertFrom-AimDatum $p.Van; $pt = ConvertFrom-AimDatum $p.Tot
    New-AimKeuze "$($p.Periode)" ("$($p.Periode)   (" + $(if ($pv.Day -eq 1 -and $pt -eq $pv.AddMonths(1).AddDays(-1)) { $pv.ToString('MM-yyyy') } else { "$($pv.ToString('dd-MM')) - $($pt.ToString('dd-MM-yy'))" }) + ')') }) }
  $C.cmbAimVan.ItemsSource = & $maak; $C.cmbAimTot.ItemsSource = & $maak
  $C.cmbAimVan.SelectedIndex = 0
  # tot: de laatste periode die al voorbij is (anders de laatste van het jaar, of de eerste als het jaar nog moet beginnen)
  $vandaag = (Get-Date).Date
  $af = @(for ($i = 0; $i -lt $ps.Count; $i++) { if ((ConvertFrom-AimDatum $ps[$i].Tot) -lt $vandaag) { $i } })
  $C.cmbAimTot.SelectedIndex = if ($af.Count) { $af[-1] } else { 0 }
}
function Update-AimPeriode {
  $j = Get-AimJaarSel; $t = $C.cmbAimTot.SelectedItem; if (-not $j -or -not $t) { return }
  $p = @($j.Perioden | Where-Object { "$($_.Periode)" -eq $t.Code })[0]
  if ($p) { $C.txtAimPeriode.Text = (ConvertFrom-AimDatum $p.Tot).ToString('MMyy') }
}
function Get-AimJaren([switch]$Stil) {
  $div = "$($C.cmbAimAdmin.SelectedValue)"; if (-not $div) { if (-not $Stil) { Show-Melding 'Kies eerst een Exact-administratie.' }; return }
  if ($script:Proc) { if (-not $Stil) { Show-Melding 'Er loopt al een verwerking. Wacht tot ze klaar is.' }; return }
  $script:AimJarenVoor = $div
  Start-Eol "-AimJaren -AimDivisie $div -Json" {
    param($json, $code, $err)
    $f = $json | Where-Object { $_.PSObject.Properties['Fout'] } | Select-Object -Last 1
    if ($f) { Set-AimResultaat '#FDECEB' '#8C1D17' (T 'Boekjaren ophalen mislukt.') ("$(Convert-EolTekst $f.Fout)" + $(if ($f.Uitleg) { "`n$(T 'Wat te doen:') $($f.Uitleg)" })); return }
    $j = $json | Where-Object { $_.PSObject.Properties['Jaren'] } | Select-Object -Last 1
    if (-not $j) { Set-AimResultaat '#FDECEB' '#8C1D17' (T 'Boekjaren ophalen mislukt.') "$err"; return }
    $script:AimJaren["$($j.Divisie)"] = @($j.Jaren)
    if ("$($C.cmbAimAdmin.SelectedValue)" -eq "$($j.Divisie)") { Show-AimJaren "$($j.Divisie)" }
  } 'Boekjaren ophalen uit Exact' -LogVak txtAimLog
}
function Set-AimResultaat([string]$bg, [string]$fg, [string]$t, [string]$sub) {
  $C.bnrAim.Background = Get-Kwast $bg; $C.txtAimResultaat.Foreground = Get-Kwast $fg; $C.txtAimResultaat.Text = $t
  $C.txtAimResultaatSub.Text = "$sub"; $C.txtAimResultaatSub.Visibility = if ($sub) { 'Visible' } else { 'Collapsed' }
}
function Start-Aim {
  $div = "$($C.cmbAimAdmin.SelectedValue)"; if (-not $div) { throw (T 'Kies eerst een Exact-administratie.') }
  if (-not $C.txtAimBM.Text.Trim()) { throw (T 'Vul de BM-code van de dealer in (AIM-instellingen voor deze administratie).') }
  $jaar = $C.cmbAimJaar.SelectedItem; $van = $C.cmbAimVan.SelectedItem; $tot = $C.cmbAimTot.SelectedItem
  if (-not $jaar -or -not $van -or -not $tot) { throw (T 'Kies het boekjaar en de periodes (klik eventueel op vernieuwen naast de administratie).') }
  if ([int]$van.Code -gt [int]$tot.Code) { throw (T "'Van periode' ligt na 'Tot en met periode'.") }
  $per = $C.txtAimPeriode.Text.Trim(); if ($per -notmatch '^\d{4}$') { throw (T "AIM-periode '{0}' moet 4 cijfers zijn (MMJJ, bv. 0326)." $per) }
  Save-AimInstel -Stil
  $map = $C.txtAimMap.Text.Trim().TrimEnd('\'); if (-not $map) { $map = Join-Path $Root 'AIM' }
  Set-AimResultaat '#EEF0F7' '#1F2D6C' (T 'Bezig: {0} ...' (T 'AIM-bestand maken'))
  foreach ($n in 'btnAimBekijk', 'btnAimExcel', 'btnAimOpen') { $C[$n].IsEnabled = $false }
  Start-Eol "-Aim -AimDivisie $div -AimJaar $($jaar.Code) -AimVan $($van.Code) -AimTot $($tot.Code) -AimPeriode $per -AimMap $(Quote $map) -Json" {
    param($json, $code, $err)
    $f = $json | Where-Object { $_.PSObject.Properties['Fout'] } | Select-Object -Last 1
    $j = $json | Where-Object { $_.PSObject.Properties['Txt'] } | Select-Object -Last 1
    if ($f -or -not $j) {
      $m = if ($f) { "$(Convert-EolTekst $f.Fout)" + $(if ($f.Uitleg) { "`n$(T 'Wat te doen:') $($f.Uitleg)" }) } else { "$err" }
      Set-AimResultaat '#FDECEB' '#8C1D17' (T 'AIM-bestand maken mislukt.') $m; return
    }
    $script:AimLaatste = $j
    $w = @($j.Waarschuwingen | Where-Object { $_ })
    $sub = (T '{0} regels, som {1}' $j.Regels ([decimal]$j.Som).ToString('N2', $NL)) + "`n" + $j.Txt + $(if ($w.Count) { "`n" + (T 'LET OP: {0}' ($w -join '; ')) })
    if ($w.Count) { Set-AimResultaat '#FBF3DD' '#6B4E00' (T 'AIM-bestand gemaakt, met opmerkingen.') $sub }
    else { Set-AimResultaat '#E3F4EA' '#17683F' (T 'AIM-bestand gemaakt.') $sub }
    foreach ($n in 'btnAimBekijk', 'btnAimExcel', 'btnAimOpen') { $C[$n].IsEnabled = $true }
  } 'AIM-bestand maken' -LogVak txtAimLog
}
function Read-AimTxt([string]$pad) {   # regels van het AIM-bestand -> rijen (de kop AA.. en voet XX.. apart)
  $lijnen = [IO.File]::ReadAllLines($pad, [Text.Encoding]::GetEncoding(1252))
  $rijen = New-Object Collections.Generic.List[object]
  foreach ($x in $lijnen) {
    if ($x.Length -lt 35 -or $x -match '^(AA|XX)') { continue }
    $sl = $x.Substring(0, $x.Length - 23); $b = [decimal]::Parse($x.Substring($x.Length - 23, 22).Trim(), [Globalization.NumberStyles]::Number, $NL)
    if ($x.EndsWith('-')) { $b = -$b }
    $rijen.Add([pscustomobject]@{ Sleutel = $sl; Rekening = $sl.Substring(0, [Math]::Min(6, $sl.Length)); Kostenplaats = $(if ($sl.Length -ge 9) { $sl.Substring(6, 3) }); Dagboek = $(if ($sl.Length -ge 12) { $sl.Substring(9) }); Bedrag = $b })
  }
  , $rijen.ToArray()
}
function Show-AimInhoud {
  $j = $script:AimLaatste; if (-not $j -or -not (Test-Path -LiteralPath $j.Txt)) { Show-Melding 'Maak eerst een AIM-bestand.'; return }
  $rijen = Read-AimTxt $j.Txt
  $som = [decimal]0; foreach ($r in $rijen) { $som += $r.Bedrag }
  $titel = Split-Path $j.Txt -Leaf
  $sub = (T 'BM-code {0}, administratie {1}, boekjaar {2} periode {3} t/m {4}' $j.BMCode $j.Divisie $j.Jaar $j.Van $j.Tot) + '  ·  ' + (T '{0} regels, som {1}' $rijen.Count $som.ToString('N2', $NL))
  $script:AimToon = @{ Rijen = $rijen; Titel = $titel; Sub = $sub }
  Show-Detail $titel $sub (ConvertTo-Tabel $rijen @('Sleutel', 'Rekening', 'Kostenplaats', 'Dagboek', 'Bedrag')) -Enkel -Afdruk {
    $t = $script:AimToon; $doc = New-AfdrukDoc $t.Titel @($t.Sub)
    $kol = @(@((T 'Sleutel'), 3, $false), @((T 'Rekening'), 2, $false), @((T 'Kostenplaats'), 2, $false), @((T 'Dagboek'), 2, $false), @((T 'Bedrag'), 3, $true))
    $lijst = New-Object Collections.Generic.List[object]
    foreach ($r in $t.Rijen) { $lijst.Add(@($r.Sleutel, $r.Rekening, $r.Kostenplaats, $r.Dagboek, (Format-AfdrukBedrag $r.Bedrag))) }
    Add-AfdrukTabel $doc $kol $lijst; $doc
  }
}
$C.cmbAimAdmin.Add_SelectionChanged({ Invoke-Veilig {
  $div = "$($C.cmbAimAdmin.SelectedValue)"; if (-not $div) { return }
  Show-AimInstel $div; Show-AimJaren $div
  if (-not $script:AimJaren.ContainsKey($div) -and $C.tabs.SelectedItem -eq $C.tabAim -and -not $script:Proc) { Get-AimJaren -Stil }
} })
$C.cmbAimJaar.Add_SelectionChanged({ Invoke-Veilig { Show-AimPerioden } })
$C.cmbAimTot.Add_SelectionChanged({ Invoke-Veilig { Update-AimPeriode } })
$C.btnAimJaren.Add_Click({ Invoke-Veilig { Get-AimJaren } })
$C.btnAimBewaar.Add_Click({ Invoke-Veilig { Save-AimInstel } })
$C.btnAimMaak.Add_Click({ Invoke-Veilig { Start-Aim } })
$C.btnAimBekijk.Add_Click({ Invoke-Veilig { Show-AimInhoud } })
$C.btnAimOpen.Add_Click({ Invoke-Veilig { Start-Process notepad.exe -ArgumentList (Quote $script:AimLaatste.Txt) } })
$C.btnAimExcel.Add_Click({ Invoke-Veilig { Start-Process $script:AimLaatste.Csv } })
$C.btnAimMapOpen.Add_Click({ Invoke-Veilig {
  $m = $C.txtAimMap.Text.Trim(); if (-not $m) { $m = Join-Path $Root 'AIM' }
  if (-not (Test-Path -LiteralPath $m)) { New-Item -ItemType Directory -Force -Path $m | Out-Null }
  Start-Process explorer.exe -ArgumentList (Quote $m) } })
$C.btnAimKiesMap.Add_Click({ Invoke-Veilig {
  Add-Type -AssemblyName System.Windows.Forms
  $dlg = New-Object Windows.Forms.FolderBrowserDialog; $dlg.Description = T 'Map voor het AIM-bestand'
  if ($C.txtAimMap.Text -and (Test-Path -LiteralPath $C.txtAimMap.Text)) { $dlg.SelectedPath = $C.txtAimMap.Text }
  if ($dlg.ShowDialog() -eq 'OK') { $C.txtAimMap.Text = $dlg.SelectedPath }
} })
$C.tabs.Add_SelectionChanged({ if ($_.OriginalSource -eq $C.tabs -and $C.tabs.SelectedItem -eq $C.tabAim) { Invoke-Veilig {
  Show-AimAdmins
  $div = "$($C.cmbAimAdmin.SelectedValue)"; if ($div -and -not $script:AimJaren.ContainsKey($div) -and -not $script:Proc) { Get-AimJaren -Stil }
} } })

# ================================================================= Kredietcontrole (Exact -> GDS)
# eol_koppeling.ps1 -Krediet [-Proef] -Json: Creditcheck.txt (formaat oude tool) + CRE_*.XML in EolKredietMap (proef: werk\).
$script:KredietLaatste = @()
function Save-KredietMap {
  $h = @{}; if (Test-Path $InstBestand) { $o = Import-PowerShellDataFile $InstBestand; foreach ($k in $o.Keys) { $h[$k] = $o[$k] } }
  $h.EolKredietMap = $C.txtKredietMap.Text.Trim().TrimEnd('\')
  Save-InstellingenBestand $h
}
function Set-KredietResultaat([string]$bg, [string]$fg, [string]$t, [string]$sub) {
  $C.bnrKrediet.Background = Get-Kwast $bg; $C.txtKredietResultaat.Foreground = Get-Kwast $fg; $C.txtKredietResultaat.Text = $t
  $C.txtKredietResultaatSub.Text = "$sub"; $C.txtKredietResultaatSub.Visibility = if ($sub) { 'Visible' } else { 'Collapsed' }
}
function Start-Krediet([switch]$Proef) {
  Save-KredietMap
  if (-not $Proef) {
    if (-not $script:Cfg.EolKredietMap) { throw (T 'Vul eerst de map op de GDS-share voor de kredietcontrole in.') }
    $ok = Show-Dialoog -Titel 'Kredietcontrole naar GDS' -Soort Upload -Kop 'Kredietcontrole naar GDS sturen?' `
      -Tekst (T 'De kredietlimiet en het openstaande saldo van alle klanten worden uit Exact gehaald en in deze map op de GDS-share gezet:') -Lijst @(, @("$($script:Cfg.EolKredietMap)", '')) `
      -Voetnoot 'Creditcheck.txt wordt telkens overschreven. In Exact wordt niets gewijzigd.' -Ja 'Sturen' -Nee 'Annuleren' -GeenStandaard
    if (-not $ok) { return }
  }
  $C.btnKredietBekijk.IsEnabled = $false; $C.btnKredietMapOpen.IsEnabled = $false
  Set-KredietResultaat '#EEF0F7' '#1F2D6C' (T 'Bezig: {0} ...' (T 'Kredietcontrole'))
  Start-Eol "-Krediet -Json$(if ($Proef) { ' -Proef' })" {
    param($json, $code, $err)
    $res = @($json | Where-Object { $_.PSObject.Properties['Krediet'] })
    $script:KredietLaatste = $res
    if (-not $res.Count -or $code) {
      $m = (@($C.txtKredietLog.Text -split "`r?`n" | Where-Object { $_ -match 'FOUT|overgeslagen' }) | Select-Object -Last 3) -join "`n"
      if (-not $m) { $m = "$err" }
      Set-KredietResultaat '#FDECEB' '#8C1D17' (T 'Kredietcontrole mislukt.') $m; return
    }
    $sub = (@($res | ForEach-Object { (T 'Dealer {0}: {1} klanten, {2} openstaande posten' $_.Dealer $_.Klanten $_.Posten) + "`n" + $_.Txt }) -join "`n")
    if ($res[0].Proef) { Set-KredietResultaat '#FBF3DD' '#6B4E00' (T 'Proef klaar: bestanden gemaakt in de map werk, niets naar GDS.') $sub }
    else { Set-KredietResultaat '#E3F4EA' '#17683F' (T 'Kredietcontrole naar GDS gestuurd.') $sub }
    $C.btnKredietBekijk.IsEnabled = $true; $C.btnKredietMapOpen.IsEnabled = $true
  } $(if ($Proef) { 'Kredietcontrole (proef)' } else { 'Kredietcontrole naar GDS' }) -LogLeeg -LogVak txtKredietLog
}
function Show-KredietInhoud {
  $r = @($script:KredietLaatste)[0]; if (-not $r -or -not (Test-Path -LiteralPath $r.Txt)) { Show-Melding 'Maak eerst een proef of stuur de kredietcontrole.'; return }
  $rijen = New-Object Collections.Generic.List[object]
  foreach ($x in [IO.File]::ReadAllLines($r.Txt, [Text.Encoding]::GetEncoding(1252))) {
    if ($x.Length -lt 50) { continue }
    $rijen.Add([pscustomobject]@{ Klant = $x.Substring(0, 10).Trim(); Kredietlimiet = [decimal]::Parse($x.Substring(10, 20).Trim(), [Globalization.CultureInfo]::InvariantCulture); Openstaand = [decimal]::Parse($x.Substring(30, 20).Trim(), [Globalization.CultureInfo]::InvariantCulture) })
  }
  $titel = Split-Path $r.Txt -Leaf; $som = [decimal]0; foreach ($x in $rijen) { $som += $x.Openstaand }
  $sub = (T 'Dealer {0}: {1} klanten, {2} openstaande posten' $r.Dealer $rijen.Count $r.Posten) + '  ·  ' + (T 'openstaand in totaal {0}' $som.ToString('N2', $NL))
  $script:KredietToon = @{ Rijen = $rijen.ToArray(); Titel = $titel; Sub = $sub }
  $tabel = ConvertTo-Tabel $rijen.ToArray() @('Klant', 'Kredietlimiet', 'Openstaand')
  Show-Detail $titel $sub $tabel -Enkel -Afdruk {
    $t = $script:KredietToon; $doc = New-AfdrukDoc $t.Titel @($t.Sub)
    $lijst = New-Object Collections.Generic.List[object]
    foreach ($x in $t.Rijen) { $lijst.Add(@($x.Klant, (Format-AfdrukBedrag $x.Kredietlimiet), (Format-AfdrukBedrag $x.Openstaand))) }
    Add-AfdrukTabel $doc @(@((T 'Klant'), 2, $false), @((T 'Kredietlimiet'), 3, $true), @((T 'Openstaand'), 3, $true)) $lijst; $doc
  }
}
$C.txtKredietMap.Text = "$($script:Cfg.EolKredietMap)"
$C.btnKredietBewaar.Add_Click({ Invoke-Veilig { Save-KredietMap; Set-Voet (T 'Opgeslagen om {0}' (Get-Date).ToString('HH:mm')) } })
$C.btnKredietProef.Add_Click({ Invoke-Veilig { Start-Krediet -Proef } })
$C.btnKredietStuur.Add_Click({ Invoke-Veilig { Start-Krediet } })
$C.btnKredietBekijk.Add_Click({ Invoke-Veilig { Show-KredietInhoud } })
$C.btnKredietMapOpen.Add_Click({ Invoke-Veilig { $r = @($script:KredietLaatste)[0]; if ($r) { Start-Process explorer.exe -ArgumentList ('/select,' + (Quote $r.Txt)) } } })

# ================================================================= taal
# Taal wijzigen = instellingen bewaren (wat op het scherm staat), Taal in eol_instellingen.psd1 zetten en het
# programma opnieuw starten (alle teksten worden bij het opbouwen van het venster vertaald).
function Set-Taal([string]$nieuw) {
  if (-not $script:EolTalen.Contains($nieuw) -or $nieuw -eq $script:Taal) { return }
  if ($script:Proc) { Show-Melding 'Er loopt al een verwerking. Wacht tot ze klaar is.'; return }
  try { Save-Instellingen -Stil } catch {}   # onvolledige instellingen mogen het wisselen niet tegenhouden
  $h = @{}; if (Test-Path $InstBestand) { $o = Import-PowerShellDataFile $InstBestand; foreach ($k in $o.Keys) { $h[$k] = $o[$k] } }
  $h.Taal = $nieuw
  Save-InstellingenBestand $h
  $arg = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$PSCommandPath`" -Tab $($C.tabs.SelectedIndex)"
  Start-Process (Join-Path $PSHOME 'powershell.exe') -ArgumentList $arg -WorkingDirectory $Scripts -WindowStyle Hidden
  $script:UpdateBezig = $true; $W.Close()
}
$C.lblTaal.Text = $script:Taal.ToUpper()
$menu = New-Object Windows.Controls.ContextMenu; $menu.Style = $W.FindResource('Menu')
foreach ($t in $script:EolTalen.Keys) {
  $mi = New-Object Windows.Controls.MenuItem; $mi.Header = $script:EolTalen[$t]; $mi.Tag = $t; $mi.IsCheckable = $true; $mi.IsChecked = ($t -eq $script:Taal); $mi.Style = $W.FindResource('MenuRegel')
  $mi.Add_Click({ Invoke-Veilig { Set-Taal $this.Tag } }); [void]$menu.Items.Add($mi)
}
$C.btnTaal.ContextMenu = $menu
$C.btnTaal.Add_Click({ $C.btnTaal.ContextMenu.PlacementTarget = $C.btnTaal; $C.btnTaal.ContextMenu.Placement = 'Bottom'; $C.btnTaal.ContextMenu.IsOpen = $true })
foreach ($t in $script:EolTalen.Keys) { $it = New-Object Windows.Controls.ComboBoxItem; $it.Content = $script:EolTalen[$t]; $it.Tag = $t; [void]$C.cmbTaal.Items.Add($it); if ($t -eq $script:Taal) { $C.cmbTaal.SelectedItem = $it } }
$C.cmbTaal.Add_SelectionChanged({ $it = $C.cmbTaal.SelectedItem; if ($it) { Invoke-Veilig { Set-Taal $it.Tag } } })

# ================================================================= start
Show-Instellingen
Update-Status
Update-Teller
$C.lblVersie.Text = T 'Versie {0}' $script:Versie
# git-checkout van een andere branch dan main (bv. dev): duidelijk tonen, zodat ze niet verward wordt met de echte installatie
$gitKop = Join-Path $Root '.git\HEAD'
if (Test-Path $gitKop) { $tak = ((Get-Content $gitKop -Raw) -replace '^ref: refs/heads/', '').Trim(); if ($tak -and $tak -ne 'main' -and $tak.Length -lt 40) { $C.lblVersie.Text += "  ·  $($tak.ToUpper())"; $W.Title += " ($($tak.ToUpper()))" } }
if ($Tab) { $C.tabs.SelectedIndex = [int]$Tab }

if ($Schermafdruk) {   # testmodus: venster buiten beeld, optioneel lijst ophalen / proef, PNG bewaren, sluiten
  $W.WindowStartupLocation = 'Manual'; $W.Left = -3000; $W.Top = 0; $W.ShowActivated = $false
  if ($env:EOL_GUI_BREEDTE) { $W.Width = [int]$env:EOL_GUI_BREEDTE }   # bv. 1050 = MinWidth: lange (Franse) teksten moeten dan nog passen
  if ($env:EOL_GUI_HOOGTE) { $W.Height = [int]$env:EOL_GUI_HOOGTE }     # bv. 2200: hele instellingenpagina zonder scrollen
  $W.Show(); $W.UpdateLayout()
  function Wait-Gui { $s = [Diagnostics.Stopwatch]::StartNew(); do { $W.Dispatcher.Invoke([action] {}, 'ContextIdle'); Start-Sleep -Milliseconds 100 } while (($script:Proc -or $script:Timer.IsEnabled) -and $s.Elapsed.TotalSeconds -lt 180) }
  if ($env:EOL_GUI_TEST -match 'dialoog') { $script:DlgSchermafdruk = $Schermafdruk -replace '\.png$', '-dlg{0}.png'; $script:DlgNr = 0 }
  if ($env:EOL_GUI_TEST -match 'lijst|proef|echt|voortgang|bewerk') { Get-Bestanden; Wait-Gui }
  if ($env:EOL_GUI_TEST -match 'bewerk') { $C.dgBestanden.SelectedItem = @($script:Rijen | Where-Object { $_.Soort -eq $(if ($env:EOL_GUI_TEST -match 'acc') { 'ACC' } else { 'MUT' }) })[0]; Show-Bewerk; Wait-Gui }
  if ($env:EOL_GUI_TEST -match 'meer') { Get-Bestanden; Wait-Gui; foreach ($r in $script:Rijen) { $r.Kies = ($env:EOL_GUI_TEST -notmatch 'acc' -or $r.Soort -eq 'ACC') }; Show-Inhoud; Wait-Gui }   # alle (of alle ACC) aangevinkt
  elseif ($env:EOL_GUI_TEST -match 'afdruk' -and $env:EOL_GUI_TEST -notmatch '^(aim|krediet)|klanten') { Get-Bestanden; Wait-Gui; $C.dgBestanden.SelectedItem = @($script:Rijen | Where-Object { $_.Soort -eq $(if ($env:EOL_GUI_TEST -match 'acc') { 'ACC' } else { 'MUT' }) })[0]; Show-Inhoud; Wait-Gui }
  if ($env:EOL_GUI_TEST -match 'inhoud') { $C.dgBestanden.SelectedItem = @($script:Rijen | Where-Object { $_.Soort -eq 'MUT' })[0]; Show-Inhoud; Wait-Gui }
  if ($env:EOL_GUI_TEST -match 'proefbekijk') { foreach ($r in $script:Rijen) { if ($r.Kiesbaar) { $r.Kies = $true } }; Start-Verwerking -Proef; Wait-Gui; Wait-Gui; Show-ProefBoekingen }
  if ($env:EOL_GUI_TEST -eq 'nietverwerken') {   # alle dealers zonder administratie op '— Niet verwerken —' zetten, opslaan, bestanden opnieuw ophalen
    Get-Bestanden; Wait-Gui; foreach ($r in $script:Dealers) { if (-not "$($r.Administratie)".Trim()) { $r.Administratie = '-' } }; Save-Instellingen; Get-Bestanden; Wait-Gui
  }
  if ($env:EOL_GUI_TEST -eq 'stippen') { $C.tabs.SelectedItem = $C.tabInstellingen }   # instellingen: bewaard wachtwoord/secret = 5 bolletjes
  if ($env:EOL_GUI_TEST -eq 'oog') { $C.tabs.SelectedItem = $C.tabInstellingen; Set-SharePwZicht $true }   # instellingen met het share-wachtwoord zichtbaar
  if ($env:EOL_GUI_TEST -match '^aim') {   # AIM-tabblad: boekjaren ophalen (bij het openen), bestand maken, eventueel inhoud/afdruk
    $C.tabs.SelectedItem = $C.tabAim; Wait-Gui; Wait-Gui
    if ($env:EOL_GUI_PERIODE) { $v, $t = $env:EOL_GUI_PERIODE -split '-'; $C.cmbAimVan.SelectedIndex = [int]$v - 1; $C.cmbAimTot.SelectedIndex = [int]$t - 1 }
    if ($env:EOL_GUI_TEST -match 'maak|bekijk|afdruk') { Start-Aim; Wait-Gui; Wait-Gui }
    if ($env:EOL_GUI_TEST -match 'bekijk|afdruk') { Show-AimInhoud }
  }
  if ($env:EOL_GUI_TEST -match '^krediet') {   # kredietcontrole: proef (werk\), eventueel inhoud/afdruk
    $C.tabs.SelectedItem = $C.tabKrediet; Start-Krediet -Proef; Wait-Gui; Wait-Gui
    if ($env:EOL_GUI_TEST -match 'bekijk|afdruk') { Show-KredietInhoud }
  }
  if ($env:EOL_GUI_TEST -eq 'logboek') {   # tabblad Logboek met de nieuwste log, vertaald in de taal van het programma
    $C.tabs.SelectedItem = $C.tabLogboek; Update-Logs; $C.lstLogs.SelectedIndex = 0; Wait-Gui }
  if ($env:EOL_GUI_TEST -eq 'hulp') { Show-Handleiding 'exact-app' }   # handleiding als <schermafdruk>-hulp.png
  if ($env:EOL_GUI_TEST -eq 'klik') {   # echte klik in het dialoogvenster: Ja -> True, Nee -> False, Esc -> False
    $uit = foreach ($k in 'Ja', 'Nee', 'Esc') { $script:DlgKlik = $k; "$k=$(Show-Dialoog -Kop 'Test' -Tekst 'klik' -Ja 'Ja' -Nee 'Nee')" }
    $script:DlgKlik = 'Ja'; $uit += "Confirm-Vraag=$(Confirm-Vraag "Vraag?`n`nUitleg")"; $script:DlgKlik = $null
    [IO.File]::WriteAllText(($Schermafdruk -replace '\.png$', '-klik.txt'), ($uit -join ' '))
  }
  if ($env:EOL_GUI_TEST -eq 'update') {   # opstartcontrole: doen alsof we 1.0.0 zijn; bijwerken zelf niet uitvoeren
    $script:Cfg.UpdateUit = $false; $script:DlgSchermafdruk = $Schermafdruk -replace '\.png$', '-dlg{0}.png'; $script:DlgNr = 0
    $script:Versie = '1.0.0'; function Install-Update($rel) { Set-Voet "TEST: zou bijwerken naar $($rel.Versie) ($($rel.Naam), sha256 $($rel.Sha256.Substring(0,12)))" }
    Test-Update; $s = [Diagnostics.Stopwatch]::StartNew(); do { $W.Dispatcher.Invoke([action] {}, 'ContextIdle'); Start-Sleep -Milliseconds 100 } while ($s.Elapsed.TotalSeconds -lt 10 -and -not ($C.lblVoet.Text -like 'TEST*'))
  }
  if ($env:EOL_GUI_TEST -eq 'dialoog') {   # alle soorten dialogen als PNG + hoofdvenster na een echte run
    Get-Bestanden; Wait-Gui
    foreach ($r in $script:Rijen) { $r.Kies = ($r.Kiesbaar -and $r.Soort -eq 'MUT') }
    Start-Verwerking; Wait-Gui; Wait-Gui
    Show-Melding "Bestanden ophalen mislukt.`n`nDe netwerknaam kan niet worden gevonden. Kijk de share-instellingen na." 'GDS-share' 'Warning'
    Show-Melding "Bijwerken is niet gelukt.`n`nHet gedownloade bestand is niet in orde (controlegetal klopt niet). Er is niets gewijzigd." 'Bijwerken' 'Error'
    Copy-Resultaat; [IO.File]::WriteAllText(($Schermafdruk -replace '\.png$', '-klembord.txt'), [Windows.Clipboard]::GetText(), [Text.Encoding]::UTF8)
    [void](Show-Dialoog -Titel 'Nieuwe versie' -Soort Update -Kop 'Versie 1.2.0 is beschikbaar' -Tekst "Je gebruikt versie $($script:Versie).`n`nWat is er nieuw:`n- Sneller: ongewijzigde klanten worden overgeslagen`n- Knop Kopiëren bij het resultaat" -Voetnoot 'Het programma sluit even af en start daarna vanzelf opnieuw. Je instellingen, de Exact-koppeling en het logboek blijven behouden.' -Ja 'Nu bijwerken' -Nee 'Later')
  }
  if ($env:EOL_GUI_TEST -eq 'voortgang') {   # proef op alles, schermafdruk midden in een groot bestand, daarna na afloop
    foreach ($r in $script:Rijen) { $r.Kies = $r.Kiesbaar }
    Start-Verwerking -Proef
    $s = [Diagnostics.Stopwatch]::StartNew(); do { $W.Dispatcher.Invoke([action] {}, 'ContextIdle'); Start-Sleep -Milliseconds 100 } while ($s.Elapsed.TotalSeconds -lt 120 -and $script:Proc -and $C.txtDetail.Text -notmatch 'boeking [1-9]\d* van')
    $W.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
    $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap([int]$W.ActualWidth, [int]$W.ActualHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($W); $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $fs = [IO.File]::Create(($Schermafdruk -replace '\.png$', '-bezig.png')); $enc.Save($fs); $fs.Close()
    [IO.File]::WriteAllText(($Schermafdruk -replace '\.png$', '-bezig.txt'), "frac=$($script:VgFrac) bar=$($C.barVoortgang.Width)/$($C.barVoortgang.ActualWidth) trk=$($C.trkVoortgang.ActualWidth) best=$($script:VgBestanden -join ',')")
    Wait-Gui; Wait-Gui
  }
  if ($env:EOL_GUI_TEST -match '^(proef|echt)$') {
    foreach ($r in $script:Rijen) { if ($r.Kiesbaar -and $r.Dealer -eq @($script:Rijen | Where-Object Kiesbaar)[0].Dealer) { $r.Kies = $true } }
    if ($env:EOL_GUI_TEST -match 'echt' -and -not $script:DlgSchermafdruk) { function Show-Dialoog { $true } }
    Start-Verwerking -Proef:($env:EOL_GUI_TEST -match 'proef'); Wait-Gui; Wait-Gui
  }
  if ($env:EOL_GUI_TEST -match '^(proef|echt)klanten') {   # verwerking + venster met de nieuwe/bijgewerkte klanten (afdruk: ook afdrukvoorbeeld)
    foreach ($r in $script:Rijen) { if ($r.Kiesbaar -and $r.Soort -eq 'ACC') { $r.Kies = $true } }
    if ($env:EOL_GUI_TEST -match '^echt') { function Show-Dialoog { $true } }
    Start-Verwerking -Proef:($env:EOL_GUI_TEST -match '^proef'); Wait-Gui; Wait-Gui; Show-KlantenLijst
  }
  if ($env:EOL_GUI_TEST -eq 'keuzelijst') {   # uitgeklapte keuzelijst (dealers) en taalmenu apart als PNG (popups staan in een eigen venster)
    function Save-Element($el, $pad) {
      $el.UpdateLayout(); $b = New-Object Windows.Media.Imaging.RenderTargetBitmap([int]$el.ActualWidth, [int]$el.ActualHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
      $b.Render($el); $e = New-Object Windows.Media.Imaging.PngBitmapEncoder; $e.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($b)); $f = [IO.File]::Create($pad); $e.Save($f); $f.Close()
    }
    $W.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
    $cmb = $null; $stack = @($C.dgDealers); while ($stack.Count -and -not $cmb) { $x = $stack[0]; $stack = @($stack | Select-Object -Skip 1)
      if ($x -is [Windows.Controls.ComboBox]) { $cmb = $x } else { for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($x); $i++) { $stack += [Windows.Media.VisualTreeHelper]::GetChild($x, $i) } } }
    if ($cmb) { $cmb.IsDropDownOpen = $true; $W.Dispatcher.Invoke([action] {}, 'ApplicationIdle'); Start-Sleep -Milliseconds 400; $W.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
      Save-Element $cmb.Template.FindName('PART_Popup', $cmb).Child ($Schermafdruk -replace '\.png$', '-uitklap.png'); $cmb.IsDropDownOpen = $false }
    $m = $C.btnTaal.ContextMenu; $m.PlacementTarget = $C.btnTaal; $m.IsOpen = $true; $W.Dispatcher.Invoke([action] {}, 'ApplicationIdle'); Start-Sleep -Milliseconds 300
    Save-Element $m ($Schermafdruk -replace '\.png$', '-menu.png'); $m.IsOpen = $false
  }
  $W.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
  $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap([int]$W.ActualWidth, [int]$W.ActualHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
  $bmp.Render($W); $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
  $fs = [IO.File]::Create($Schermafdruk); $enc.Save($fs); $fs.Close(); $W.Close(); return
}
# share in orde: bestanden meteen ophalen (ook als Exact/dealers nog niet klaar zijn: zo komen de dealers in de tabel)
if (-not @(Get-ShareOntbreekt).Count) { $W.Add_ContentRendered({ Invoke-Veilig { Get-Bestanden } }) }
elseif (-not $Tab) { $W.Add_ContentRendered({ Show-ShareInstelling }) }
$W.Add_ContentRendered({ try { Test-Update } catch {} })
[void]$W.ShowDialog()
