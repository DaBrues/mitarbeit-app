# Tauscht das Makro "Mitarbeit" in allen Kursdateien (.xlsm) eines Ordners gegen die neue Fassung aus.
# Aufruf: powershell -ExecutionPolicy Bypass -File makro-austauschen.ps1 -Ordner "C:\...\Notenmanagement"
param(
  [Parameter(Mandatory = $true)][string]$Ordner,
  [string]$Bas = ""
)
if (-not $Bas) { $Bas = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) "Aktualisieren.bas" }
$ErrorActionPreference = "Stop"
$sec = "HKCU:\Software\Microsoft\Office\16.0\Excel\Security"
$alt = (Get-ItemProperty -Path $sec -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
New-Item -Path $sec -Force | Out-Null
Set-ItemProperty -Path $sec -Name AccessVBOM -Value 1 -Type DWord   # nur während des Austauschs
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 3
try {
  Get-ChildItem -Path $Ordner -Recurse -Filter *.xlsm | Where-Object { $_.Name -notlike "~$*" -and $_.FullName -notmatch "Sicherung" } | ForEach-Object {
    try {
      $wb = $xl.Workbooks.Open($_.FullName)
      $vbc = $wb.VBProject.VBComponents
      $alteMod = $null
      foreach ($c in $vbc) { if ($c.Name -eq "Mitarbeit") { $alteMod = $c } }
      if ($alteMod) {
        $vbc.Remove($alteMod)
        $vbc.Import($Bas) | Out-Null
        $wb.Save()
        Write-Output "ausgetauscht: $($_.FullName)"
      } else { Write-Output "kein Makro Mitarbeit: $($_.FullName)" }
      $wb.Close($false)
    } catch { Write-Output "Fehler bei $($_.FullName): $($_.Exception.Message)" }
  }
}
finally {
  $xl.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
  if ($null -eq $alt) { Remove-ItemProperty -Path $sec -Name AccessVBOM -ErrorAction SilentlyContinue }
  else { Set-ItemProperty -Path $sec -Name AccessVBOM -Value $alt -Type DWord }
}
