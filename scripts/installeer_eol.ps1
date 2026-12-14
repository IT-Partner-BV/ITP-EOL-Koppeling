<#
.SYNOPSIS
  Installeert het programma "Exact Online-koppeling" (eol_gui.ps1): map naar C:\Tools\<pakketnaam> en snelkoppeling op het bureaublad.
.DESCRIPTION
  Starten via Installeer.cmd in de uitgepakte map (dubbelklikken). Toont een venster in de stijl van het programma:
  - Taal kiezen (Nederlands / Français / English); later te wijzigen in het programma (Instellingen > 7. Taal).
  - Kopieert het pakket naar C:\Tools\<naam van de pakketmap> (bv. C:\Tools\KlantEOL), of werkt een bestaande installatie bij.
    Een bestaande klant.psd1 / eol_instellingen.psd1 en de mappen logs, archief en werk blijven onaangeroerd (update = veilig).
  - Snelkoppeling "Exact Online-koppeling" op het bureaublad en in het Startmenu van de huidige Windows-gebruiker.
  - Daarna kan het programma meteen gestart worden.
  Wachtwoorden en de Exact-aanmelding worden per Windows-gebruiker versleuteld bewaard: elke gebruiker die het
  programma gebruikt, stelt die eenmalig in (Instellingen), of gebruik altijd dezelfde Windows-gebruiker.
.PARAMETER Schermafdruk
  Test: venster buiten beeld tonen, als PNG bewaren en sluiten (er wordt niets geïnstalleerd).
#>
param([string]$Doel, [string]$Taal, [string]$Schermafdruk)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml
$gevraagdeTaal = "$Taal".ToLower()   # -Taal = $script:Taal: eerst bewaren
$Scripts = $PSScriptRoot
$bron = (Resolve-Path (Join-Path $Scripts '..')).Path
. (Join-Path $Scripts 'eol_taal.ps1')

try {
# Al geïnstalleerd (snelkoppeling "Exact Online-koppeling*" op het bureaublad of in het Startmenu)? Dan daar bijwerken:
# instellingen, klant.psd1, logs en archief blijven staan. Zo begint enkel een echt nieuwe installatie van nul.
$RegSleutel = 'HKCU:\Software\IT Partner\Exact Online-koppeling'
if (-not $Doel) {   # 1. installatiepad uit het register (gezet bij elke installatie), ook als de snelkoppelingen weg zijn
  try { $r = (Get-ItemProperty $RegSleutel -ErrorAction Stop).InstallPad; if ($r -and (Test-Path (Join-Path $r 'scripts\eol_gui.ps1'))) { $Doel = $r } } catch {}
}
if (-not $Doel) {   # 2. via de snelkoppelingen (installaties van voor dit registerpad)
  $sh0 = New-Object -ComObject WScript.Shell
  foreach ($m in @([Environment]::GetFolderPath('Desktop'), (Join-Path ([Environment]::GetFolderPath('Programs')) 'IT Partner'))) {
    foreach ($l in @(Get-ChildItem $m -Filter 'Exact Online-koppeling*.lnk' -ErrorAction SilentlyContinue)) {
      if ($sh0.CreateShortcut($l.FullName).Arguments -match '-File "([^"]+\\scripts\\eol_gui\.ps1)"' -and (Test-Path $Matches[1])) { $Doel = Split-Path (Split-Path $Matches[1]); break }
    }
    if ($Doel) { break }
  }
}
# Pakket van GitHub (ITP-EOL-Koppeling-1.2.3): vaste map zonder versienummer, zodat een latere installatie dezelfde map gebruikt
# Mapnaam van het pakket enkel gebruiken als het er een is (KlantEOL, ITP-EOL-Koppeling-1.2.3); is de zip bv. rechtstreeks
# in Downloads uitgepakt, dan gewoon C:\Tools\ITP-EOL-Koppeling.
function Test-Schrijfbaar([string]$pad) {
  # Kan deze Windows-gebruiker hier installeren? Test: een map aanmaken in de dichtste bestaande map (meteen weer weg).
  try {
    if (-not [IO.Path]::IsPathRooted($pad)) { return $false }
    $p = [IO.Path]::GetFullPath($pad); while ($p -and -not (Test-Path -LiteralPath $p)) { $p = Split-Path $p }
    if (-not $p) { return $false }
    $t = Join-Path $p ('eoltest-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    New-Item -ItemType Directory $t -ErrorAction Stop | Out-Null; Remove-Item -LiteralPath $t -Force; $true
  } catch { $false }
}
if (-not $Doel) {
  $leaf = (Split-Path $bron -Leaf) -replace '-\d+\.\d+\.\d+$', ''
  if ($leaf -notmatch '(?i)EOL|Koppeling') { $leaf = 'ITP-EOL-Koppeling' }
  $Doel = Join-Path 'C:\Tools' $leaf
  # Geen rechten op C:\Tools (gewone gebruiker)? Dan in het eigen profiel voorstellen; de gebruiker kan altijd zelf een map kiezen.
  if (-not (Test-Schrijfbaar $Doel)) { $Doel = Join-Path $env:LOCALAPPDATA $leaf }
}
$script:Voorstel = $Doel
$bestaand = Test-Path (Join-Path $Doel 'scripts\eol_gui.ps1')

# Taal: die van een bestaande installatie, anders die van Windows (Engels als Windows geen NL/FR is)
$instPad = Join-Path $Doel 'eol_instellingen.psd1'
$oud = if (Test-Path $instPad) { try { Import-PowerShellDataFile $instPad } catch { @{} } } else { @{} }
$script:Taal = Get-EolTaal $oud
if ($script:EolTalen.Contains($gevraagdeTaal)) { $script:Taal = $gevraagdeTaal }

$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Width="600" SizeToContent="Height" ResizeMode="NoResize" Background="#F6F7FA"
        FontFamily="Segoe UI" WindowStartupLocation="CenterScreen" UseLayoutRounding="True">
 <Window.Resources>
  <Style x:Key="Knop" TargetType="Button">
   <Setter Property="Background" Value="White"/><Setter Property="Foreground" Value="#1B2137"/>
   <Setter Property="BorderBrush" Value="#C9CFE6"/><Setter Property="BorderThickness" Value="1"/>
   <Setter Property="Padding" Value="18,8"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="FontSize" Value="13"/><Setter Property="Cursor" Value="Hand"/>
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
  <Style x:Key="Kaart" TargetType="Border">
   <Setter Property="Background" Value="White"/><Setter Property="CornerRadius" Value="12"/><Setter Property="BorderBrush" Value="#E2E5EE"/>
   <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="22,20"/>
   <Setter Property="Effect"><Setter.Value><DropShadowEffect Color="#16204D" BlurRadius="22" ShadowDepth="3" Direction="270" Opacity="0.07"/></Setter.Value></Setter>
  </Style>
  <Style x:Key="KaartTitel" TargetType="TextBlock"><Setter Property="FontSize" Value="15"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="#1F2D6C"/><Setter Property="Margin" Value="0,0,0,2"/></Style>
  <Style x:Key="Uitleg" TargetType="TextBlock"><Setter Property="FontSize" Value="12"/><Setter Property="Foreground" Value="#5C6379"/><Setter Property="TextWrapping" Value="Wrap"/></Style>
  <!-- taaltegel -->
  <Style x:Key="Tegel" TargetType="RadioButton">
   <Setter Property="Cursor" Value="Hand"/><Setter Property="Margin" Value="0,0,10,0"/><Setter Property="GroupName" Value="taal"/>
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
    <Border x:Name="b" Background="White" BorderBrush="#C9CFE6" BorderThickness="1" CornerRadius="8" Padding="14,12">
     <Grid>
      <StackPanel>
       <TextBlock Text="{TemplateBinding Tag}" FontSize="20" FontWeight="SemiBold" Foreground="#1F2D6C"/>
       <TextBlock Text="{TemplateBinding Content}" FontSize="13" Foreground="#5C6379" Margin="0,2,0,0"/>
      </StackPanel>
      <Border x:Name="v" Width="20" Height="20" CornerRadius="10" Background="#1F2D6C" HorizontalAlignment="Right" VerticalAlignment="Top" Visibility="Collapsed">
       <TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE73E;" Foreground="White" FontSize="10" HorizontalAlignment="Center" VerticalAlignment="Center"/>
      </Border>
     </Grid>
    </Border>
    <ControlTemplate.Triggers>
     <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="#1F2D6C"/></Trigger>
     <Trigger Property="IsChecked" Value="True">
      <Setter TargetName="b" Property="BorderBrush" Value="#1F2D6C"/><Setter TargetName="b" Property="BorderThickness" Value="2"/>
      <Setter TargetName="b" Property="Background" Value="#EEF0F7"/><Setter TargetName="b" Property="Padding" Value="13,11"/>
      <Setter TargetName="v" Property="Visibility" Value="Visible"/>
     </Trigger>
    </ControlTemplate.Triggers>
   </ControlTemplate></Setter.Value></Setter>
  </Style>
 </Window.Resources>
 <DockPanel>
  <!-- kop -->
  <Border DockPanel.Dock="Top" Background="#1F2D6C" Padding="22,14">
   <StackPanel Orientation="Horizontal">
    <ContentControl x:Name="logoHost" Height="48" Margin="0,0,18,0" VerticalAlignment="Center" Focusable="False"/>
    <Border Width="1" Height="34" Background="#DCB53F" Opacity="0.6" Margin="0,0,18,0" VerticalAlignment="Center"/>
    <StackPanel VerticalAlignment="Center">
     <TextBlock Foreground="White" FontSize="20" FontWeight="SemiBold"><Run Text="GDS"/><Run Text="  &#x2192;  " Foreground="#DCB53F"/><Run Text="Exact Online"/></TextBlock>
     <TextBlock x:Name="lblSub" Foreground="#C9CFE6" FontSize="12" Margin="0,1,0,0"/>
    </StackPanel>
   </StackPanel>
  </Border>
  <Border DockPanel.Dock="Top" Height="3"><Border.Background><LinearGradientBrush StartPoint="0,0" EndPoint="1,0"><GradientStop Color="#1F2D6C" Offset="0"/><GradientStop Color="#DCB53F" Offset="1"/></LinearGradientBrush></Border.Background></Border>
  <!-- knoppen -->
  <Border DockPanel.Dock="Bottom" Background="White" BorderBrush="#E2E5EE" BorderThickness="0,1,0,0" Padding="22,12">
   <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
    <Button x:Name="btnAnnuleer" Style="{StaticResource Knop}" IsCancel="True"/>
    <Button x:Name="btnInstalleer" Style="{StaticResource Primair}" IsDefault="True"/>
    <Button x:Name="btnStart" Style="{StaticResource Primair}" Visibility="Collapsed"/>
   </StackPanel>
  </Border>
  <StackPanel Margin="22,20,22,22">
   <!-- keuze -->
   <StackPanel x:Name="pnlKeuze">
    <Border Style="{StaticResource Kaart}" Margin="0,0,0,14">
     <StackPanel>
      <TextBlock x:Name="lblTaalTitel" Style="{StaticResource KaartTitel}"/>
      <TextBlock x:Name="lblTaalUitleg" Style="{StaticResource Uitleg}" Margin="0,0,0,14"/>
      <UniformGrid Columns="3" Margin="0,0,-10,0">
       <RadioButton x:Name="rbNl" Style="{StaticResource Tegel}" Tag="NL" Content="Nederlands"/>
       <RadioButton x:Name="rbFr" Style="{StaticResource Tegel}" Tag="FR" Content="Français"/>
       <RadioButton x:Name="rbEn" Style="{StaticResource Tegel}" Tag="EN" Content="English"/>
      </UniformGrid>
     </StackPanel>
    </Border>
    <Border Style="{StaticResource Kaart}">
     <StackPanel>
      <TextBlock x:Name="lblDoelTitel" Style="{StaticResource KaartTitel}"/>
      <TextBlock x:Name="lblDoelUitleg" Style="{StaticResource Uitleg}" Margin="0,0,0,10"/>
      <DockPanel>
       <Button x:Name="btnBladeren" DockPanel.Dock="Right" Style="{StaticResource Knop}" Padding="14,6">
        <StackPanel Orientation="Horizontal"><TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE8B7;" FontSize="13" Margin="0,0,8,0" VerticalAlignment="Center"/><TextBlock x:Name="lblBladeren" VerticalAlignment="Center"/></StackPanel>
       </Button>
       <TextBox x:Name="txtDoel" FontSize="13" Padding="8,6" BorderBrush="#C9CFE6" VerticalContentAlignment="Center"/>
      </DockPanel>
      <TextBlock x:Name="lblDoelFout" FontSize="12" Foreground="#B3261E" TextWrapping="Wrap" Margin="0,8,0,0" Visibility="Collapsed"/>
      <Border x:Name="bnrBestaand" Background="#FFF7E0" BorderBrush="#F0D58A" BorderThickness="1" CornerRadius="6" Padding="12,9" Margin="0,12,0,0" Visibility="Collapsed">
       <TextBlock x:Name="lblBestaand" FontSize="12" Foreground="#6B5200" TextWrapping="Wrap"/>
      </Border>
     </StackPanel>
    </Border>
   </StackPanel>
   <!-- bezig -->
   <Border x:Name="pnlBezig" Style="{StaticResource Kaart}" Visibility="Collapsed">
    <StackPanel>
     <TextBlock x:Name="lblBezigTitel" Style="{StaticResource KaartTitel}"/>
     <TextBlock x:Name="lblStap" Style="{StaticResource Uitleg}" Margin="0,2,0,12"/>
     <ProgressBar IsIndeterminate="True" Height="4" Foreground="#1F2D6C" Background="#E2E5EE" BorderThickness="0"/>
    </StackPanel>
   </Border>
   <!-- klaar -->
   <Border x:Name="pnlKlaar" Style="{StaticResource Kaart}" Visibility="Collapsed">
    <DockPanel>
     <Border DockPanel.Dock="Left" Width="40" Height="40" CornerRadius="20" Background="#E7F4EC" Margin="0,0,16,0" VerticalAlignment="Top">
      <TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE73E;" Foreground="#17683F" FontSize="18" HorizontalAlignment="Center" VerticalAlignment="Center"/>
     </Border>
     <StackPanel>
      <TextBlock x:Name="lblKlaarTitel" Style="{StaticResource KaartTitel}" Foreground="#17683F"/>
      <TextBlock x:Name="lblKlaarTekst" Style="{StaticResource Uitleg}" FontSize="13" Margin="0,4,0,0"/>
     </StackPanel>
    </DockPanel>
   </Border>
   <!-- fout -->
   <Border x:Name="pnlFout" Style="{StaticResource Kaart}" Visibility="Collapsed">
    <DockPanel>
     <Border DockPanel.Dock="Left" Width="40" Height="40" CornerRadius="20" Background="#FDECEB" Margin="0,0,16,0" VerticalAlignment="Top">
      <TextBlock FontFamily="Segoe MDL2 Assets" Text="&#xE711;" Foreground="#B3261E" FontSize="16" HorizontalAlignment="Center" VerticalAlignment="Center"/>
     </Border>
     <StackPanel>
      <TextBlock x:Name="lblFoutTitel" Style="{StaticResource KaartTitel}" Foreground="#B3261E"/>
      <TextBox x:Name="txtFout" FontSize="12" Foreground="#8C1D17" TextWrapping="Wrap" IsReadOnly="True" BorderThickness="0" Background="Transparent" Margin="0,4,0,0"/>
      <TextBlock x:Name="lblFoutUitleg" Style="{StaticResource Uitleg}" Margin="0,8,0,0"/>
     </StackPanel>
    </DockPanel>
   </Border>
  </StackPanel>
 </DockPanel>
</Window>
'@
$W = [Windows.Markup.XamlReader]::Parse($xaml)
$C = @{}; foreach ($n in ([regex]::Matches($xaml, 'x:Name="(\w+)"') | ForEach-Object { $_.Groups[1].Value })) { $C[$n] = $W.FindName($n) }
$ico = Join-Path $Scripts 'eol.ico'
if (Test-Path $ico) { try { $W.Icon = [Windows.Media.Imaging.BitmapFrame]::Create((New-Object Uri $ico)) } catch {} }
try {
  $logoXaml = Join-Path $Scripts 'itpartner_logo.xaml'; $logoPng = Join-Path $Scripts 'itpartner_logo.png'
  if (Test-Path $logoXaml) { $C.logoHost.Content = [Windows.Markup.XamlReader]::Parse([IO.File]::ReadAllText($logoXaml)) }
  elseif (Test-Path $logoPng) { $img = New-Object Windows.Controls.Image; $img.Source = New-Object Windows.Media.Imaging.BitmapImage (New-Object Uri $logoPng); $C.logoHost.Content = $img }
} catch {}

$kp = Join-Path $Doel 'klant.psd1'; if (-not (Test-Path $kp)) { $kp = Join-Path $bron 'klant.psd1' }
$cfg = if (Test-Path $kp) { try { Import-PowerShellDataFile $kp } catch { @{} } } else { @{} }
$naam = 'Exact Online-koppeling' + $(if ($cfg.Klant) { " $($cfg.Klant)" })
$gui = Join-Path $Doel 'scripts\eol_gui.ps1'
$C.txtDoel.Text = $Doel
if ($bestaand) { $C.bnrBestaand.Visibility = 'Visible' }

# Andere map gekozen: doel, bestaande installatie en teksten opnieuw bepalen
function Update-Doel {
  $script:Doel = $C.txtDoel.Text.Trim().TrimEnd('\')
  $script:bestaand = [bool]($script:Doel -and [IO.Path]::IsPathRooted($script:Doel) -and (Test-Path -LiteralPath (Join-Path $script:Doel 'scripts\eol_gui.ps1')))
  $script:instPad = Join-Path $script:Doel 'eol_instellingen.psd1'
  $script:gui = Join-Path $script:Doel 'scripts\eol_gui.ps1'
  $C.bnrBestaand.Visibility = $(if ($script:bestaand) { 'Visible' } else { 'Collapsed' })
  $C.lblDoelFout.Visibility = 'Collapsed'
  Set-Teksten
}

function Set-Teksten {   # alle teksten in de gekozen taal (meteen bij het aanklikken van een taal)
  $W.Title = "$(T 'Exact Online-koppeling') - $(T 'Installatie')"
  $C.lblSub.Text = $(if ($bestaand) { T 'Bijwerken' } else { T 'Installatie' }) + $(if ($cfg.Klant) { "  ·  $($cfg.Klant)" })
  $C.lblTaalTitel.Text = T 'Taal van het programma'
  $C.lblTaalUitleg.Text = T 'Later te wijzigen in het programma (Instellingen > 7. Taal). De logboeken blijven in het Nederlands.'
  $C.lblDoelTitel.Text = T 'Installeren in'
  $C.lblDoelUitleg.Text = T 'Voorgesteld: {0}. Geen rechten op die map? Kies een map waarin je mag schrijven, bv. in je eigen profiel.' $script:Voorstel
  $C.lblBladeren.Text = T 'Bladeren ...'
  $C.lblBestaand.Text = T 'Het programma is hier al geïnstalleerd en wordt bijgewerkt. De instellingen, de Exact-koppeling en het logboek blijven behouden.'
  $C.btnAnnuleer.Content = T 'Annuleren'
  $C.btnInstalleer.Content = $(if ($bestaand) { T 'Bijwerken' } else { T 'Installeren' })
  $C.btnStart.Content = T 'Programma starten'
  $C.lblBezigTitel.Text = $(if ($bestaand) { T 'Bezig met bijwerken ...' } else { T 'Bezig met installeren ...' })
  $C.lblKlaarTitel.Text = $(if ($bestaand) { T 'Bijgewerkt' } else { T 'Geïnstalleerd' })
  $C.lblKlaarTekst.Text = T "Het programma staat in {0}. Je vindt het terug via de snelkoppeling '{1}' op het bureaublad en in het Startmenu." $Doel $naam
  $C.lblFoutTitel.Text = T 'Installatie mislukt'
  $C.lblFoutUitleg.Text = T 'Er is niets gestart. Stuur deze melding door naar IT Partner.'
}
$rb = @{ nl = $C.rbNl; fr = $C.rbFr; en = $C.rbEn }
$rb[$script:Taal].IsChecked = $true
$C.rbNl.Add_Checked({ $script:Taal = 'nl'; Set-Teksten }); $C.rbFr.Add_Checked({ $script:Taal = 'fr'; Set-Teksten }); $C.rbEn.Add_Checked({ $script:Taal = 'en'; Set-Teksten })
Set-Teksten
$C.txtDoel.Add_TextChanged({ Update-Doel })
$C.btnBladeren.Add_Click({
  Add-Type -AssemblyName System.Windows.Forms
  $dlg = New-Object Windows.Forms.FolderBrowserDialog
  $dlg.Description = T 'Kies de map waarin het programma geïnstalleerd wordt.'
  $dlg.ShowNewFolderButton = $true
  $p = $C.txtDoel.Text.Trim(); while ($p -and -not (Test-Path -LiteralPath $p)) { $p = Split-Path $p }; if ($p) { $dlg.SelectedPath = $p }
  if ($dlg.ShowDialog() -eq 'OK') {
    # gekozen map zonder programma erin: submap met de programmanaam voorstellen (zo komt alles samen in één map)
    $k = $dlg.SelectedPath
    if (-not (Test-Path (Join-Path $k 'scripts\eol_gui.ps1')) -and (Split-Path $k -Leaf) -ne (Split-Path $script:Voorstel -Leaf)) { $k = Join-Path $k (Split-Path $script:Voorstel -Leaf) }
    $C.txtDoel.Text = $k
  }
})

function Show-Stap([string]$t) { $C.lblStap.Text = $t; $W.Dispatcher.Invoke([action] {}, [Windows.Threading.DispatcherPriority]::Background) }

function Install-Eol {
  Show-Stap (T 'Bestanden kopiëren ...')
  # Enkel de onderdelen van het programma kopiëren (scripts, Installeer.cmd, klant.psd1), nooit de hele map waarin het
  # pakket staat: is de zip rechtstreeks in Downloads uitgepakt, dan blijft de rest van Downloads waar ze is.
  if ($bron.TrimEnd('\') -ne $Doel.TrimEnd('\')) {
    New-Item -ItemType Directory -Force (Join-Path $Doel 'scripts') | Out-Null
    $arg = @((Join-Path $bron 'scripts'), (Join-Path $Doel 'scripts'), '/E', '/NJH', '/NJS', '/NP', '/NFL', '/NDL', '/R:2', '/W:2')
    $p = Start-Process robocopy -ArgumentList ($arg | ForEach-Object { if ($_ -match '\s') { "`"$($_.TrimEnd('\'))`"" } else { $_ } }) -WindowStyle Hidden -PassThru
    while (-not $p.HasExited) { $W.Dispatcher.Invoke([action] {}, [Windows.Threading.DispatcherPriority]::Background); Start-Sleep -Milliseconds 50 }
    if ($p.ExitCode -ge 8) { throw (T 'Kopiëren mislukt (robocopy {0})' $p.ExitCode) }
    $cmd = Join-Path $bron 'Installeer.cmd'; if (Test-Path $cmd) { Copy-Item $cmd $Doel -Force }
    # klant.psd1 van het pakket enkel bij een nieuwe installatie (een bestaande blijft zoals ze is)
    $kpBron = Join-Path $bron 'klant.psd1'; if ((Test-Path $kpBron) -and -not (Test-Path (Join-Path $Doel 'klant.psd1'))) { Copy-Item $kpBron $Doel }
  }
  Get-ChildItem (Join-Path $Doel 'scripts') -Recurse -File | Unblock-File

  Show-Stap (T 'Taal instellen ...')   # Taal = '..' in eol_instellingen.psd1 (de rest van het bestand blijft zoals het is)
  $r = "  Taal = '$($script:Taal)'"
  if (Test-Path $instPad) {
    $regels = @(Get-Content $instPad -Encoding UTF8)
    if ($regels -match '^\s*Taal\s*=') { $regels = @($regels | ForEach-Object { if ($_ -match '^\s*Taal\s*=') { $r } else { $_ } }) }
    else { $j = [array]::LastIndexOf([string[]]$regels, ($regels | Where-Object { $_.Trim() -eq '}' } | Select-Object -Last 1)); $regels = @($regels[0..($j - 1)]) + $r + @($regels[$j..($regels.Count - 1)]) }
  } else { $regels = @('# Instellingen van het programma "Exact Online-koppeling" (eol_gui.ps1).', '# Overschrijven klant.psd1. Liefst aanpassen via het programma.', '@{', $r, '}') }
  Set-Content -Path $instPad -Value $regels -Encoding UTF8

  # installatiepad onthouden voor een latere installatie/update (per Windows-gebruiker)
  try { if (-not (Test-Path $RegSleutel)) { New-Item $RegSleutel -Force | Out-Null }; Set-ItemProperty $RegSleutel -Name InstallPad -Value $Doel } catch {}

  Show-Stap (T 'Snelkoppelingen maken ...')
  $sh = New-Object -ComObject WScript.Shell
  foreach ($map in @([Environment]::GetFolderPath('Desktop'), (Join-Path ([Environment]::GetFolderPath('Programs')) 'IT Partner'))) {
    New-Item -ItemType Directory -Force $map | Out-Null
    $lnk = $sh.CreateShortcut((Join-Path $map "$naam.lnk"))
    $lnk.TargetPath = Join-Path $PSHOME 'powershell.exe'
    $lnk.Arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$gui`""
    $lnk.WorkingDirectory = Join-Path $Doel 'scripts'
    $lnk.IconLocation = (Join-Path $Doel 'scripts\eol.ico') + ',0'
    $lnk.Description = T 'GDS-bestanden (Volvo) naar Exact Online sturen'
    $lnk.WindowStyle = 7
    $lnk.Save()
  }
}

$C.btnInstalleer.Add_Click({
  Update-Doel
  if (-not $script:Doel -or -not [IO.Path]::IsPathRooted($script:Doel)) {
    $C.lblDoelFout.Text = T 'Vul een volledige map in (bv. {0}).' $script:Voorstel; $C.lblDoelFout.Visibility = 'Visible'; [void]$C.txtDoel.Focus(); return
  }
  if (-not (Test-Schrijfbaar $script:Doel)) {
    $C.lblDoelFout.Text = T 'Je hebt geen schrijfrechten op {0}. Kies een andere map, bv. {1}.' $script:Doel (Join-Path $env:LOCALAPPDATA (Split-Path $script:Voorstel -Leaf))
    $C.lblDoelFout.Visibility = 'Visible'; [void]$C.txtDoel.Focus(); return
  }
  $C.pnlKeuze.Visibility = 'Collapsed'; $C.pnlBezig.Visibility = 'Visible'
  $C.btnInstalleer.Visibility = 'Collapsed'; $C.btnAnnuleer.IsEnabled = $false
  try {
    Install-Eol
    $C.pnlBezig.Visibility = 'Collapsed'; $C.pnlKlaar.Visibility = 'Visible'
    $C.btnAnnuleer.Content = T 'Sluiten'; $C.btnAnnuleer.IsEnabled = $true
    $C.btnStart.Visibility = 'Visible'; $C.btnStart.IsDefault = $true; [void]$C.btnStart.Focus()
  } catch {
    $C.pnlBezig.Visibility = 'Collapsed'; $C.pnlFout.Visibility = 'Visible'
    $C.txtFout.Text = $_.Exception.Message
    $C.btnAnnuleer.Content = T 'Sluiten'; $C.btnAnnuleer.IsEnabled = $true
  }
})
$C.btnAnnuleer.Add_Click({ $W.Close() })
$C.btnStart.Add_Click({
  Start-Process (Join-Path $PSHOME 'powershell.exe') -ArgumentList "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$gui`"" -WorkingDirectory (Join-Path $Doel 'scripts')
  $W.Close()
})

if ($Schermafdruk) {   # testmodus: venster buiten beeld, PNG bewaren (optioneel de eindtoestand: $env:EOL_INST_TEST = klaar|fout)
  $W.WindowStartupLocation = 'Manual'; $W.Left = -3000; $W.Top = 0; $W.ShowActivated = $false
  switch ($env:EOL_INST_TEST) {
    'klaar' { $C.pnlKeuze.Visibility = 'Collapsed'; $C.pnlKlaar.Visibility = 'Visible'; $C.btnInstalleer.Visibility = 'Collapsed'; $C.btnAnnuleer.Content = T 'Sluiten'; $C.btnStart.Visibility = 'Visible' }
    'bezig' { $C.pnlKeuze.Visibility = 'Collapsed'; $C.pnlBezig.Visibility = 'Visible'; $C.btnInstalleer.Visibility = 'Collapsed'; $C.lblStap.Text = T 'Bestanden kopiëren ...' }
    'fout' { $C.pnlKeuze.Visibility = 'Collapsed'; $C.pnlFout.Visibility = 'Visible'; $C.btnInstalleer.Visibility = 'Collapsed'; $C.btnAnnuleer.Content = T 'Sluiten'; $C.txtFout.Text = 'Toegang geweigerd: C:\Tools\Test' }
  }
  $W.Show(); $W.UpdateLayout(); $W.Dispatcher.Invoke([action] {}, 'ContextIdle')
  if ($env:EOL_INST_TEST -eq 'padfout') { $C.txtDoel.Text = 'C:\Windows\EOL-test'; $C.btnInstalleer.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Button]::ClickEvent))); $W.UpdateLayout(); $W.Dispatcher.Invoke([action] {}, 'ContextIdle') }
  if ($env:EOL_INST_TEST -eq 'installeer') { $C.btnInstalleer.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Button]::ClickEvent))); $W.UpdateLayout(); $W.Dispatcher.Invoke([action] {}, 'ContextIdle') }
  $rtb = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]$W.ActualWidth), ([int]$W.ActualHeight), 96, 96, ([Windows.Media.PixelFormats]::Pbgra32)
  $rtb.Render($W.Content)
  $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb))
  $fs = [IO.File]::Create($Schermafdruk); $enc.Save($fs); $fs.Close(); $W.Close()
  return
}
[void]$W.ShowDialog()
} catch {
  # zonder consolevenster: fout altijd zichtbaar maken
  [void][Windows.MessageBox]::Show("$(T 'Installatie mislukt')`n`n$($_.Exception.Message)", (T 'Exact Online-koppeling'), 'OK', 'Error')
  exit 1
}
