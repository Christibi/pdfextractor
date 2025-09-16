# PDF Extractor (Streamlit)

## Installation (Windows / PowerShell)

```powershell
cd "C:\Users\USER\Desktop\extraction"
python -m venv .venv
. .venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Installer Tesseract (pour OCR)

- Téléchargez l’installateur Windows: `https://github.com/UB-Mannheim/tesseract/wiki`
- Pendant l’installation, cochez les langues souhaitées (ex: English, French) ou installez-les plus tard.
- Après installation, redémarrez PowerShell si nécessaire.
- Si `pytesseract` ne trouve pas Tesseract, définissez le chemin, par exemple:

```powershell
$env:TESSDATA_PREFIX = "C:\Program Files\Tesseract-OCR\tessdata"
$env:PATH += ";C:\Program Files\Tesseract-OCR"
```

## Lancer l'application

```powershell
streamlit run app.py
```

Ouvrez ensuite le lien indiqué (généralement `http://localhost:8501`).

## Utilisation

- Téléversez un fichier PDF.
- Activez l'OCR pour les PDFs scannés (option recommandée par défaut).
- Choisissez la/les langues OCR (ex: `eng+fra`).
- Consultez le texte extrait et les tableaux détectés.
- Téléchargez le texte (.txt) et les tableaux en Excel (.xlsx).

## Adapter au format de votre relevé

Si vos PDF suivent un format spécifique (par exemple un relevé bancaire), partagez un exemple anonymisé et les champs souhaités (date, libellé, débit, crédit, solde). Nous pourrons ajouter un parseur dédié pour transformer les tableaux/textes en un CSV structuré.

