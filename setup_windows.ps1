# Usage: Right-click > Run with PowerShell (or: powershell -ExecutionPolicy Bypass -File .\setup_windows.ps1)

$ErrorActionPreference = "Stop"

Write-Host "[1/5] Création de l'environnement virtuel (.venv)" -ForegroundColor Cyan
if (-Not (Test-Path .venv)) {
	py -m venv .venv
} else {
	Write-Host "  .venv existe déjà, on continue..."
}

Write-Host "[2/5] Activation de l'environnement" -ForegroundColor Cyan
$activate = Join-Path (Resolve-Path .venv).Path "Scripts/Activate.ps1"
if (-Not (Test-Path $activate)) {
	throw "Fichier d'activation introuvable: $activate"
}
. $activate

Write-Host "[3/5] Mise à jour de pip" -ForegroundColor Cyan
python -m pip install --upgrade pip

Write-Host "[4/5] Installation des dépendances (requirements.txt)" -ForegroundColor Cyan
if (-Not (Test-Path requirements.txt)) {
	throw "requirements.txt introuvable dans le dossier courant"
}
pip install -r requirements.txt

Write-Host "[5/5] Vérifications" -ForegroundColor Cyan
python -V
pip -V

Write-Host "Terminé. Pour activer manuellement la prochaine fois: .\\.venv\\Scripts\\Activate" -ForegroundColor Green
