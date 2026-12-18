# Richtet Kursdateien für die Mitarbeits-App ein (Windows, Excel installiert).
# Für jede Kursdatei (.xlsx mit Reiter "Sonstige Mitarbeit"):
#  - fügt das Makro "Aktualisieren" ein und legt den Knopf "Aktualisieren" an,
#  - speichert als .xlsm (Excel mit Makros) und entfernt die alte .xlsx,
#  - stellt die Verknüpfung im Erwartungshorizont auf die neue .xlsm um,
#  Den gemeinsamen Ordner "Aktualisierungsdatei" (z. B. Notenmanagement\Aktualisierungsdatei) legst du einmal selbst an.
# Aufruf: powershell -ExecutionPolicy Bypass -File einrichten.ps1 -Ordner "C:\...\Testkurse"
param(
  [Parameter(Mandatory = $true)][string]$Ordner,
  [string]$Bas = ""
)
if (-not $Bas) { $Bas = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) "Aktualisieren.bas" }
$ErrorActionPreference = "Stop"
$sec = "HKCU:\Software\Microsoft\Office\16.0\Excel\Security"
$alt = (Get-ItemProperty -Path $sec -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
New-Item -Path $sec -Force | Out-Null
Set-ItemProperty -Path $sec -Name AccessVBOM -Value 1 -Type DWord   # nur während der Einrichtung

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 3   # Makros beim Öffnen nicht ausführen
try {
  $dateien = Get-ChildItem -Path $Ordner -Recurse -Filter *.xlsx | Where-Object { $_.Name -notmatch "Erwartungshorizont" -and $_.Name -notlike "~$*" }
  foreach ($f in $dateien) {
    $wb = $xl.Workbooks.Open($f.FullName)
    $hatSomi = $false
    foreach ($ws in $wb.Worksheets) { if ($ws.Name -eq "Sonstige Mitarbeit") { $hatSomi = $true } }
    if (-not $hatSomi) { $wb.Close($false); Write-Output "übersprungen: $($f.Name)"; continue }
    $wb.VBProject.VBComponents.Import($Bas) | Out-Null
    foreach ($blatt in @("Sonstige Mitarbeit", "SoMi-Statistik")) {
      $ws = $wb.Worksheets.Item($blatt)
      $z = $ws.Range("K1")
      if ($blatt -eq "SoMi-Statistik") { $z = $ws.Range("B2").Offset(0, 25) }
      $btn = $ws.Buttons().Add($z.Left, 6, 150, 30)
      $btn.Caption = "Aktualisieren"
      $btn.OnAction = "Aktualisieren"
      $btn.Name = "KnopfAktualisieren"
    }
    $neu = [System.IO.Path]::ChangeExtension($f.FullName, ".xlsm")
    $wb.SaveAs($neu, 52)
    $wb.Close($false)
    if (Test-Path $neu) { Remove-Item $f.FullName }
    # Erwartungshorizont im selben Ordner auf die neue Datei umstellen
    Get-ChildItem -Path $f.DirectoryName -Filter "*Erwartungshorizont*.xlsx" | ForEach-Object {
      try {
        $eh = $xl.Workbooks.Open($_.FullName, 0)
        $links = $eh.LinkSources(1)
        if ($links) { foreach ($l in $links) { if ($l -like "*$($f.BaseName).xlsx") { $eh.ChangeLink($l, $neu, 1) } } }
        $eh.Save(); $eh.Close($false)
      } catch { Write-Output "Hinweis: Verknüpfung in $($_.Name) bitte von Hand umstellen (Daten > Verknüpfungen bearbeiten)." }
    }
    Write-Output "eingerichtet: $neu"
  }
}
finally {
  $xl.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
  if ($null -eq $alt) { Remove-ItemProperty -Path $sec -Name AccessVBOM -ErrorAction SilentlyContinue }
  else { Set-ItemProperty -Path $sec -Name AccessVBOM -Value $alt -Type DWord }
}
