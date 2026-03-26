<# =====================================================================
  Install-M365.ps1  (Console-only: Pre-Scan + prompts + colori)

  Scopo:
    - Rollout sicuro di Microsoft 365 Apps (Business/Enterprise C2R)
    - Rimozione automatica MSI legacy gestita dall'XML ODT (se previsto)
    - Installazione Teams (new) con Teams Bootstrapper
    - Avvio OneDrive (senza abilitare KFM/sync)
    - NESSUNA GUI WinForms, solo console con colori e domande/risposte

  Novità principali:
    - Pre-Scan integrato (Office/MSI/Teams/OneDrive, versione/canale)
    - Riepilogo a colori + conferma operatore (S/N)
    - Gate "già conforme" con messaggio: "La versione è recente ..."
    - Write-Progress sugli step chiave

  Requisiti:
    - Eseguire come Amministratore
    - setup.exe (ODT) e configuration-OfficeM365.xml nella stessa cartella,
      oppure connettività per scaricare ODT da https://aka.ms/ODT
    - teamsbootstrapper.exe nella stessa cartella (consigliato)

  Log:
    - %ProgramData%\M365_Onboarding\Logs\Install-M365_<timestamp>.log
===================================================================== #>

param(
  # Target di conformità Office Click-to-Run
  [ValidateSet('Current','MonthlyEnterprise','SemiAnnual')]
  [string]$TargetChannel = 'Current',

  # Build minima opzionale (es. '16.0.17000.00000'); $null per disattivare il check di baseline
  [string]$MinBuildCurrent = $null
)

# Impostazioni generali
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Variabili principali
$BaseDir      = Split-Path -Parent $MyInvocation.MyCommand.Path
$LogRoot      = Join-Path $env:ProgramData 'M365_Onboarding\Logs'
$LogFile      = Join-Path $LogRoot ("Install-M365_{0:yyyyMMdd_HHmmss}.log" -f (Get-Date))
$OdtExe       = Join-Path $BaseDir 'setup.exe'                    # Office Deployment Tool
$ConfigXml    = Join-Path $BaseDir 'configuration-OfficeM365.xml' # Config ODT
$TempOdtPath  = Join-Path $env:TEMP 'ODT_setup.exe'
$OdtUrl       = 'https://aka.ms/ODT'
$TeamsBootstrapper = Join-Path $BaseDir 'teamsbootstrapper.exe'

$ExitCodes    = @{
  Success                  = 0
  NotAdmin                 = 10
  PendingReboot            = 11
  MissingConfig            = 12
  OdtUnavailable           = 13
  OdtConfigureFailed       = 14
  PostStepsPartialFailure  = 15
}

# -------------------- Utility console/log --------------------

function Write-Log {
  param(
    [Parameter(Mandatory)][ValidateSet('INFO','WARN','ERROR')] [string]$Level,
    [Parameter(Mandatory)][string]$Message
  )
  $ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
  $line = "[$ts] [$Level] $Message"

  switch ($Level) {
    'INFO'  { Write-Host $line -ForegroundColor Cyan }
    'WARN'  { Write-Host $line -ForegroundColor Yellow }
    'ERROR' { Write-Host $line -ForegroundColor Red }
  }
  Add-Content -Path $LogFile -Value $line
}

function Write-Section {
  param([Parameter(Mandatory)][string]$Title)
  Write-Host ''
  Write-Host ('=' * 70) -ForegroundColor DarkGray
  Write-Host ("{0}" -f $Title) -ForegroundColor Green
  Write-Host ('=' * 70) -ForegroundColor DarkGray
}

function Prompt-YesNo {
  param(
    [Parameter(Mandatory)][string]$Question,
    [string]$Default = 'S'  # 'S' o 'N'
  )
  $defHint = if ($Default -match '^[Ss]') { 'S/n' } else { 's/N' }
  while ($true) {
    $ans = Read-Host ("{0} [{1}]" -f $Question, $defHint)
    if ([string]::IsNullOrWhiteSpace($ans)) { return ($Default -match '^[Ss]') }
    if ($ans -match '^[YySs]') { return $true }
    if ($ans -match '^[Nn]')   { return $false }
    Write-Host "Inserire S o N." -ForegroundColor Yellow
  }
}

# -------------------- Controlli preliminari --------------------

function Assert-Admin {
  $id = [Security.Principal.WindowsIdentity]::GetCurrent()
  $p  = New-Object Security.Principal.WindowsPrincipal($id)
  if (-not $p.IsInRole([Security.Principal.WindowsBuiltinRole]::Administrator)) {
    Write-Log ERROR "Esecuzione NON amministrativa. Eseguire il prompt come Amministratore."
    exit $ExitCodes.NotAdmin
  }
}

function Test-PendingReboot {
  try {
    $keys = @(
      'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending',
      'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired',
      'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\PendingFileRenameOperations'
    )
    foreach ($k in $keys) { if (Test-Path $k) { return $true } }
    return $false
  } catch { return $false }
}

function Stop-OfficeApps {
  Write-Log INFO "Chiusura applicazioni Office/Teams/OneDrive..."
  $procs = @('WINWORD','EXCEL','POWERPNT','OUTLOOK','MSACCESS','ONENOTE','onenoteim','TEAMS','ms-teams','OneDrive')
  foreach ($p in $procs) {
    Get-Process -Name $p -ErrorAction SilentlyContinue | ForEach-Object {
      try {
        Write-Log INFO ("Chiudo processo: {0} (PID={1})" -f $_.ProcessName,$_.Id)
        $_ | Stop-Process -Force
      } catch {
        Write-Log WARN ("Impossibile chiudere {0}: {1}" -f $_.ProcessName,$_.Exception.Message)
      }
    }
  }
}

# -------------------- Pre-Scan: rilevazioni --------------------

function Get-C2RInfo {
  $reg = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
  if (-not (Test-Path $reg)) { return $null }
  try {
    $p = Get-ItemProperty -Path $reg -ErrorAction Stop
    $chan = $null
    if ($p.UpdateChannel) {
      if ($p.UpdateChannel -match 'MonthlyEnterprise') { $chan = 'MonthlyEnterprise' }
      elseif ($p.UpdateChannel -match 'Current')       { $chan = 'Current' }
      elseif ($p.UpdateChannel -match 'SemiAnnual')    { $chan = 'SemiAnnual' }
    }
    [pscustomobject]@{
      Type              = 'C2R'
      Version           = $p.VersionToReport
      ProductReleaseIds = ($p.ProductReleaseIds -split ',')
      UpdateChannel     = $p.UpdateChannel
      Channel           = $chan
    }
  } catch { return $null }
}

function Get-MSIOfficePackages {
  $paths = @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
  )
  $result = @()

  foreach ($p in $paths) {
    $items = Get-ItemProperty $p -ErrorAction SilentlyContinue
    foreach ($it in $items) {
      # Lettura "safe" delle proprietà (possono mancare)
      $pubProp   = $it.PSObject.Properties['Publisher']
      $msiProp   = $it.PSObject.Properties['WindowsInstaller']
      $nameProp  = $it.PSObject.Properties['DisplayName']
      $verProp   = $it.PSObject.Properties['DisplayVersion']

      $publisher = if ($pubProp) { [string]$pubProp.Value } else { $null }
      $winMsi    = if ($msiProp) { $msiProp.Value } else { $null }
      $dispName  = if ($nameProp){ [string]$nameProp.Value } else { $null }
      $dispVer   = if ($verProp) { [string]$verProp.Value } else { $null }

      # Se non abbiamo DisplayName, salta
      if ([string]::IsNullOrWhiteSpace($dispName)) { continue }

      # Filtra SOLO voci MSI Microsoft Office/Visio/Project
      $isMicrosoft = ($publisher -like '*Microsoft*')
      $isMsi       = ($winMsi -eq 1)
      $isOfficeFam = ($dispName -match 'Office' -or $dispName -match 'Visio' -or $dispName -match 'Project')

      if ($isMicrosoft -and $isMsi -and $isOfficeFam) {
        $result += [pscustomobject]@{
          DisplayName    = $dispName
          DisplayVersion = $dispVer
        }
      }
    }
  }
  return $result
}

function Get-TeamsNewState {
  $prov = Get-ProvisionedAppPackage -Online -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -eq 'MSTeams' }
  $appx = Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq 'MSTeams' }
  return [pscustomobject]@{ Present = [bool]($prov -or $appx) }
}

function Get-OneDriveState {
  $odHklm = 'HKLM:\SOFTWARE\Microsoft\OneDrive'
  if (Test-Path $odHklm) {
    $v = (Get-ItemProperty $odHklm -ErrorAction SilentlyContinue).Version
    return [pscustomobject]@{ Mode='PerMachine'; Version=$v }
  }
  $exe1 = Join-Path $env:ProgramFiles 'Microsoft OneDrive\OneDrive.exe'
  $exe2 = Join-Path ${env:ProgramFiles(x86)} 'Microsoft OneDrive\OneDrive.exe'
  $exeU = Join-Path $env:LocalAppData 'Microsoft\OneDrive\OneDrive.exe'
  if (Test-Path $exe1) { return [pscustomobject]@{ Mode='PerMachine'; Version=$null } }
  if (Test-Path $exe2) { return [pscustomobject]@{ Mode='PerMachine'; Version=$null } }
  if (Test-Path $exeU) { return [pscustomobject]@{ Mode='PerUser';    Version=$null } }
  [pscustomobject]@{ Mode='None'; Version=$null }
}

function Test-Compliance {
  param(
    [Parameter(Mandatory=$true)]$C2RInfo,
    [Parameter(Mandatory=$true)][ValidateSet('Current','MonthlyEnterprise','SemiAnnual')][string]$TargetChannel,
    [string]$MinBuild
  )
  if (-not $C2RInfo) { return $false }

  # SKU Microsoft 365 Apps (retail) noti
  $known = @('O365BusinessRetail','O365ProPlusRetail','O365BusinessEEANoTeamsRetail','O365ProPlusEEANoTeamsRetail')
  $skuOk = $false
  foreach ($id in ($C2RInfo.ProductReleaseIds | ForEach-Object { $_.Trim() })) {
    if ($known -contains $id) { $skuOk = $true; break }
  }
  if (-not $skuOk) { return $false }

  if ($TargetChannel -and $C2RInfo.Channel -and ($C2RInfo.Channel -ne $TargetChannel)) { return $false }

  if ($MinBuild -and $C2RInfo.Version) {
    try {
      $cv = ($C2RInfo.Version -replace '[^\d\.]','')
      $mv = ($MinBuild -replace  '[^\d\.]','')
      if ($cv -lt $mv) { return $false }
    } catch {}
  }
  return $true
}

function Invoke-PreScan {
  param(
    [ValidateSet('Current','MonthlyEnterprise','SemiAnnual')][string]$TargetChannel='Current',
    [string]$MinBuildCurrent=$null
  )

  $c2r   = Get-C2RInfo
  $msi   = Get-MSIOfficePackages
  $teams = Get-TeamsNewState
  $od    = Get-OneDriveState

  $actions = New-Object System.Collections.Generic.List[string]
  $officeType    = 'None'
  $officeVersion = $null
  $officeChannel = $null
  $msiList       = @()

  if ($c2r) {
    $officeType    = 'C2R'
    $officeVersion = $c2r.Version
    $officeChannel = $c2r.Channel
  }

  if ($msi -and $msi.Count -gt 0) {
    if ($officeType -eq 'C2R') { $officeType = 'C2R+MSI' } else { $officeType = 'MSI' }
    $msiList = $msi | ForEach-Object { $_.DisplayName }
    $actions.Add("Rimozione automatica pacchetti MSI legacy (Office/Visio/Project) tramite ODT (se configurato).")
  }

  $isCompliant = $false
  if ($officeType -match 'C2R') {
    $isCompliant = Test-Compliance -C2RInfo $c2r -TargetChannel $TargetChannel -MinBuild $MinBuildCurrent
    if (-not $isCompliant) { $actions.Add("Allineamento Microsoft 365 Apps (ODT) al canale target '" + $TargetChannel + "'.") }
  } else {
    $actions.Add("Installazione Microsoft 365 Apps (ODT) - Click-to-Run.")
  }

  if (-not $teams.Present) { $actions.Add("Installazione Microsoft Teams (new) con Bootstrapper.") }
  else { $actions.Add("Teams (new) gia presente - nessuna azione.") }

  switch ($od.Mode) {
    'PerMachine' { $actions.Add("OneDrive installato (per-machine) - nessuna azione.") }
    'PerUser'    { $actions.Add("OneDrive installato (per-utente) - nessuna azione.") }
    default      { $actions.Add("OneDrive non rilevato - verra installato con Office oppure separatamente se richiesto.") }
  }

  [pscustomobject]@{
    OfficeType     = $officeType
    OfficeVersion  = $officeVersion
    OfficeChannel  = $officeChannel
    MsiPackages    = $msiList
    TeamsPresent   = [bool]$teams.Present
    OneDriveMode   = $od.Mode
    OneDriveVer    = $od.Version
    ActionsPlanned = $actions.ToArray()
    IsCompliant    = [bool]$isCompliant
  }
}

# -------------------- ODT / Teams / Post-steps --------------------

function Ensure-ODT {
  if (Test-Path $OdtExe) {
    Write-Log INFO ("ODT presente: {0}" -f $OdtExe)
    return $true
  }
  Write-Log WARN ("ODT non trovato in {0}. Provo a scaricarlo da {1} ..." -f $BaseDir,$OdtUrl)
  try {
    Invoke-WebRequest -Uri $OdtUrl -OutFile $TempOdtPath -UseBasicParsing -TimeoutSec 120
    if (-not (Test-Path $TempOdtPath)) { throw "Download ODT fallito" }
    Write-Log INFO "Eseguo estrazione ODT..."
    & $TempOdtPath /quiet /extract:$BaseDir | Out-Null
    Start-Sleep -Seconds 2
    if (Test-Path $OdtExe) {
      Write-Log INFO ("Estratto ODT in {0}" -f $BaseDir)
      Remove-Item $TempOdtPath -Force -ErrorAction SilentlyContinue
      return $true
    } else {
      throw "setup.exe non trovato dopo l'estrazione."
    }
  } catch {
    Write-Log ERROR ("ODT non disponibile: {0}" -f $_.Exception.Message)
    Write-Log ERROR "Copia manualmente 'setup.exe' (ODT) nella stessa cartella dello script e rilancia."
    return $false
  }
}

function Run-ODTConfigure {
  Write-Log INFO ("Lancio ODT con file di configurazione: {0}" -f $ConfigXml)
  $proc = Start-Process -FilePath $OdtExe -ArgumentList "/configure `"$ConfigXml`"" -PassThru -Wait -WindowStyle Hidden
  if ($proc.ExitCode -ne 0) {
    Write-Log ERROR ("setup.exe /configure ha restituito ExitCode {0}" -f $proc.ExitCode)
    return $false
  }
  Write-Log INFO "ODT /configure completato con ExitCode 0."
  return $true
}

function Verify-Installation {
  try {
    $cfgPath = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
    $ver = (Get-ItemProperty -Path $cfgPath -ErrorAction Stop).VersionToReport
    Write-Log INFO ("Versione Office ClickToRun installata: {0}" -f $ver)
    return $true
  } catch {
    Write-Log WARN ("Chiave ClickToRun non trovata: {0}" -f $_.Exception.Message)
    return $false
  }
}

function Ensure-TeamsNew {
  param(
    [string]$BootstrapperPath = $TeamsBootstrapper,
    [string]$OfflineMsixPath
  )
  # Rilevazione
  $present = $false
  try {
    $prov = Get-ProvisionedAppPackage -Online -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -eq 'MSTeams' }
    $appx = Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq 'MSTeams' }
    $present = [bool]($prov -or $appx)
  } catch {}

  if ($present) {
    Write-Log INFO "Teams (new) gia presente - nessuna azione."
    return $true
  }

  if (-not (Test-Path $BootstrapperPath)) {
    Write-Log WARN ("Teams bootstrapper non trovato: {0} - salto installazione Teams." -f $BootstrapperPath)
    return $false
  }

  try {
    Write-Log INFO "Installazione Teams (new) in corso..."
    $args = if ($OfflineMsixPath) { "-p -o `"$OfflineMsixPath`"" } else { "-p" }
    $p = Start-Process -FilePath $BootstrapperPath -ArgumentList $args -PassThru -Wait -WindowStyle Hidden
    Write-Log INFO ("Teams bootstrapper exitcode: {0}" -f $p.ExitCode)
    return ($p.ExitCode -eq 0)
  } catch {
    Write-Log ERROR ("Installazione Teams fallita: {0}" -f $_.Exception.Message)
    return $false
  }
}

function Post-Install-Apps {
  $errors = @()

  # OneDrive (per-machine o per-user)
  try {
    $oneDrivePaths = @(
      "$env:ProgramFiles\Microsoft OneDrive\OneDrive.exe",
      "$env:LocalAppData\Microsoft\OneDrive\OneDrive.exe"
    )
    $oneExe = $oneDrivePaths | Where-Object { Test-Path $_ } | Select-Object -First 1
    if ($oneExe) {
      Write-Log INFO ("Avvio OneDrive: {0} /silent" -f $oneExe)
      Start-Process -FilePath $oneExe -ArgumentList '/silent' -WindowStyle Hidden
    } else {
      Write-Log WARN "OneDrive.exe non trovato (verra installato con Office o gia presente per-utente)."
    }
  } catch { $errors += ("OneDrive: {0}" -f $_.Exception.Message) }

  if ($errors.Count -gt 0) {
    Write-Log WARN ("Post-steps completati con avvisi: {0}" -f ($errors -join '; '))
    return $false
  }
  return $true
}

# -------------------- MAIN --------------------

try {
  New-Item -ItemType Directory -Path $LogRoot -Force | Out-Null
  Write-Log INFO "===== Avvio Install-M365.ps1 ====="
  Write-Log INFO ("Cartella di lavoro: {0}" -f $BaseDir)

  Assert-Admin
  Write-Log INFO "Esecuzione con privilegi amministrativi: OK"

  if (Test-PendingReboot) {
    Write-Log ERROR "Rilevato pending reboot. Riavviare il PC e rilanciare lo script."
    exit $ExitCodes.PendingReboot
  }

  if (-not (Test-Path $ConfigXml)) {
    Write-Log ERROR ("File di configurazione ODT mancante: {0}" -f $ConfigXml)
    exit $ExitCodes.MissingConfig
  }

  # --- Pre-Scan ---
  Write-Section "Analisi preliminare del sistema"
  $pre = Invoke-PreScan -TargetChannel $TargetChannel -MinBuildCurrent $MinBuildCurrent

  # Output riepilogo a colori
  if ($pre.OfficeType -ne 'None') {
    Write-Host ("Office: {0} {1} (Channel: {2})" -f $pre.OfficeType,$pre.OfficeVersion,$pre.OfficeChannel) -ForegroundColor White
  } else {
    Write-Host "Office: non rilevato" -ForegroundColor Yellow
  }
  if ($pre.MsiPackages -and $pre.MsiPackages.Count -gt 0) {
    Write-Host ("MSI legacy rilevati: {0}" -f ($pre.MsiPackages -join '; ')) -ForegroundColor Yellow
    Write-Host "Nota: assicurarsi che l'XML ODT preveda RemoveMSI per la rimozione." -ForegroundColor DarkYellow
  } else {
    Write-Host "MSI legacy: nessuno" -ForegroundColor Gray
  }
  Write-Host ("Teams (new): {0}" -f ($(if($pre.TeamsPresent){"presente"}else{"non presente"}))) -ForegroundColor $(if($pre.TeamsPresent){"Gray"}else{"Yellow"})
  Write-Host ("OneDrive: {0} {1}" -f $pre.OneDriveMode,$pre.OneDriveVer) -ForegroundColor Gray
  Write-Host ("Azioni previste: {0}" -f ($pre.ActionsPlanned -join ' | ')) -ForegroundColor Cyan

  # Conferma operatore
  if (-not (Prompt-YesNo -Question "Procedere con l'installazione/bonifica indicata nel riepilogo?" -Default 'S')) {
    Write-Log INFO "Operatore ha scelto di NON procedere. Esco senza modifiche."
    exit $ExitCodes.Success
  }

  # Gate: già conforme
  if ($pre.IsCompliant) {
    $msg = "La versione di Microsoft 365 Apps è recente e conforme. Non è necessario reinstallare le app. Esegui soltanto l'accesso con il nuovo account Microsoft del dipendente."
    Write-Log INFO $msg
    Write-Progress -Activity "Installazione M365" -Status "Conforme: nessuna azione richiesta" -PercentComplete 100
    exit $ExitCodes.Success
  }

  # Timeline progress
  $progress = 0
  Write-Progress -Activity "Installazione M365" -Status "Preparazione" -PercentComplete $progress

  # Step: chiusura app
  $progress = 10; Write-Progress -Activity "Installazione M365" -Status "Chiudo app Office/Teams/OneDrive" -PercentComplete $progress
  Stop-OfficeApps

  # Step: ODT ensure
  $progress = 20; Write-Progress -Activity "Installazione M365" -Status "Verifica ODT" -PercentComplete $progress
  if (-not (Ensure-ODT)) {
    Write-Log ERROR "ODT non disponibile. Interrompo."
    exit $ExitCodes.OdtUnavailable
  }

  # Step: ODT /configure
  $progress = 30; Write-Progress -Activity "Installazione M365" -Status "Installazione Microsoft 365 Apps (ODT)" -PercentComplete $progress
  if (-not (Run-ODTConfigure)) {
    Write-Log ERROR "Installazione tramite ODT fallita."
    exit $ExitCodes.OdtConfigureFailed
  }

  # Step: Verify
  $progress = 80; Write-Progress -Activity "Installazione M365" -Status "Verifica installazione" -PercentComplete $progress
  $ok = Verify-Installation
  if (-not $ok) {
    Write-Log WARN "Verifica installazione non conclusiva. Controllare manualmente."
  }

  # Step: Teams new
  $progress = 90; Write-Progress -Activity "Installazione M365" -Status "Verifica/Installazione Teams (new)" -PercentComplete $progress
  $teamsOk = Ensure-TeamsNew
  if (-not $teamsOk) {
    Write-Log WARN "Teams (new) non installato o installazione non confermata."
  }

  # Step: Post-steps
  $progress = 95; Write-Progress -Activity "Installazione M365" -Status "Post-steps (OneDrive)" -PercentComplete $progress
  $postOk = Post-Install-Apps
  if (-not $postOk) {
    Write-Log WARN "Post-steps completati con avvisi."
    # Non fallisco l'intero processo: esco con codice parziale
    Write-Progress -Activity "Installazione M365" -Status "Completato con avvisi" -PercentComplete 100
    exit $ExitCodes.PostStepsPartialFailure
  }

  Write-Progress -Activity "Installazione M365" -Status "Completato" -PercentComplete 100
  Write-Log INFO "===== Completato senza errori bloccanti ====="
  exit $ExitCodes.Success

} catch {
  Write-Log ERROR ("Eccezione non gestita: {0}" -f $_.Exception.Message)
  Write-Log ERROR ("Stack: {0}" -f $_.ScriptStackTrace)
  exit 1
}