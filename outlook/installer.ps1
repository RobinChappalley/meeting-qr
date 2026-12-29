# Crée le démarrage automatique et un raccourci « Salle d'attente » sur le bureau.
# Sans droits administrateur. « installer.ps1 -Desinstaller » retire tout.
param([switch]$Desinstaller)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'fonctions.ps1')
$auto = Join-Path ([Environment]::GetFolderPath('Startup')) 'QR rendez-vous.lnk'
$bureau = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Salle d''attente.url'
if ($Desinstaller) {
    foreach ($f in $auto, $bureau) { if (Test-Path $f) { Remove-Item $f } }
    Write-Host 'Raccourcis retirés. Le programme s''arrêtera à la fermeture de la session.'; exit
}
$config = Get-Config (Join-Path $PSScriptRoot 'config.json')
$l = (New-Object -ComObject WScript.Shell).CreateShortcut($auto)
$l.TargetPath = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$l.Arguments = "-NoProfile -ExecutionPolicy RemoteSigned -WindowStyle Hidden -File `"$(Join-Path $PSScriptRoot 'demarrer.ps1')`""
$l.WorkingDirectory = $PSScriptRoot
$l.WindowStyle = 7
$l.Save()
Set-Content -Path $bureau -Encoding ASCII -Value "[InternetShortcut]`r`nURL=http://localhost:$($config.port)/controle"
Start-Process $auto
Write-Host 'Installé et démarré. Ouvre « Salle d''attente » sur le bureau pour le contrôler.'
