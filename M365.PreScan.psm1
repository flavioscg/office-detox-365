# M365.PreScan.psm1  (versione pulita ASCII, compatibile PowerShell 5)

function Get-C2RInfo {
  $reg = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
  if (-not (Test-Path $reg)) { return $null }
  try {
    $p = Get-ItemProperty -Path $reg -ErrorAction Stop
    $chan = $null
    if ($p.UpdateChannel) {
      if ($p.UpdateChannel -match 'MonthlyEnterprise') { $chan = 'MonthlyEnterprise' }
      elseif ($p.UpdateChannel -match 'Current') { $chan = 'Current' }
      elseif ($p.UpdateChannel -match 'SemiAnnual') { $chan = 'SemiAnnual' }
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
  $list = @()
  foreach ($p in $paths) {
    $items = Get-ItemProperty $p -ErrorAction SilentlyContinue | Where-Object {
      $_.Publisher -like '*Microsoft*' -and $_.WindowsInstaller -eq 1 -and
      ($_.DisplayName -match 'Office' -or $_.DisplayName -match 'Visio' -or $_.DisplayName -match 'Project')
    }
    if ($items) {
      $list += ($items | Select-Object DisplayName, DisplayVersion)
    }
  }
  return $list
}

function Get-TeamsNewState {
  $prov = Get-ProvisionedAppPackage -Online -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -eq 'MSTeams' }
  $appx = Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq 'MSTeams' }
  [pscustomobject]@{ Present = [bool]($prov -or $appx) }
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
  if (Test-Path $exeU) { return [pscustomobject]@{ Mode='PerUser'; Version=$null } }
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
  $known = @(
    'O365BusinessRetail','O365ProPlusRetail',
    'O365BusinessEEANoTeamsRetail','O365ProPlusEEANoTeamsRetail'
  )
  $skuOk = $false
  foreach ($id in ($C2RInfo.ProductReleaseIds | ForEach-Object { $_.Trim() })) {
    if ($known -contains $id) { $skuOk = $true; break }
  }
  if (-not $skuOk) { return $false }

  if ($TargetChannel -and $C2RInfo.Channel -and ($C2RInfo.Channel -ne $TargetChannel)) { return $false }

  if ($MinBuild -and $C2RInfo.Version) {
    try {
      $cv = ($C2RInfo.Version -replace '[^\d\.]','')
      $mv = ($MinBuild -replace '[^\d\.]','')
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
    $actions.Add("Rimozione automatica pacchetti MSI legacy (Office/Visio/Project).")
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

Export-ModuleMember -Function Invoke-PreScan