# Synora

## English

Synora is a local Windows application that enriches an Excel product catalog with information and images found on the web.

### License

**License: Proprietary. Free for individual personal and non-commercial use only. All business, professional, institutional, and organizational use is strictly prohibited.**

Synora is **not open-source software**. Public source-code availability does not grant reuse rights. The processing engine remains the author's intellectual property. Third-party components retain their respective licenses.

See [LICENSE](LICENSE) for the full terms and permissions contact.

### Workflow

1. Import an `.xlsx` or `.xlsm` file.
2. Verify the detected columns.
3. Choose image selection, product enrichment, and thread count.
4. Click **Run**.
5. Preview the enriched workbook or download it to a chosen location.

The original file is never overwritten. Synora creates a separate result in `exports/` and stores downloaded images in a folder associated with that result. Existing processed rows are reused when the result already exists.

### Accepted Excel columns

Synora recognizes these column names (case, accents, spaces, and punctuation are ignored):

| Role | Accepted column names |
| --- | --- |
| Reference | `Reference`, `Ref`, `Reference produit`, `Code`, `Code produit`, `SKU`, `EAN`, `Code article`, `Article`, `No article`, `ID` |
| Designation | `Designation`, `Description`, `Produit`, `Libelle`, `Nom`, `Nom produit`, `Titre`, `Intitule`, `Designation produit`, `Libelle produit`, `Product`, `Name`, `Title` |
| Brand | `Marque`, `Brand`, `Fabricant`, `Marque fabricant`, `Manufacturer`, `Marque produit` |
| Model | `Modele`, `Model`, `Modele produit`, `Reference modele`, `Ref modele`, `Model number`, `Numero de modele` |
| Product URL | `URL produit`, `URL`, `Lien`, `Lien produit`, `Page`, `Page produit`, `URL page`, `Lien fiche`, `Fiche produit`, `Product URL`, `Link`, `URL source`, `Source` |

At least one **Designation** or **Product URL** column must be detected for the workbook to be accepted. Reference, brand, model, and URL columns are optional, but providing them improves product matching.

### Development

Requirements: Python 3.11 or newer.

```bat
python -m pip install -r requirements.txt
python main.py
```

On Windows, the first launch may ask for Qt WebEngine network permission.

### Tests

```bat
python -m unittest discover -s tests -v
```

The synthetic tests cover Excel import, column detection, separate result creation, and offline mode.

### Portable Windows build

```bat
build_windows.bat
```

The script uses the active virtual environment when available. You can explicitly select an interpreter:

```bat
set PYTHON_EXE=C:\SynoraEnv\Scripts\python.exe
build_windows.bat
```

When no virtual environment is active, the script creates and uses a local
`.venv` directory. This avoids installing PySide6 in a deeply nested Windows
user package directory.

A successful build creates:

```text
build\dist\Synora\Synora.exe
```

The build script also creates a `Synora.lnk` shortcut on the Windows desktop.
The shortcut uses the Synora icon and targets the portable executable.

The portable build stores runtime data under `%LOCALAPPDATA%\Synora`. Set
`SYNORA_DATA_DIR` to use another writable directory.

The distribution intentionally uses `--onedir`: Qt WebEngine, Qt libraries, and resources must remain beside the executable. Copy the complete `build\dist\Synora` directory to distribute the application.

To launch the application:

```bat
launch_synora_gnome.bat
```

The launcher starts the compiled distribution when it exists. Otherwise, it runs `main.py` with `PYTHON_EXE`, the active virtual environment, or `python`.

### Project structure

- `main.py`: Qt application entry point.
- `config.py`: local paths and resources.
- `core/extracteur_produits.py`: integrated extraction engine.
- `core/engine.py`: Qt processing adapter.
- `core/excel_manager.py`: workbook inspection, detection, and output.
- `core/image_manager.py`: image download and archiving.
- `core/cache_manager.py`: engine JSON cache configuration.
- `ui/`: window, QWebChannel bridge, and styles.
- `frontend_gnome/`: HTML/CSS/JavaScript interface.
- `data/`: runtime cache, temporary files, and logs.
- `exports/`: enriched Excel files.

### Network behavior

The engine uses available search engines without API keys. Internet access is required to search for products and images. If no engine is available, processing returns an error or an unmatched result. A generic image is explicitly marked as generic and is never presented as an exact match.

### Known limitations

- Result quality depends on accessible pages and website anti-bot protections.
- Qt WebEngine may require a 64-bit Windows architecture compatible with PySide6.
- The first PyInstaller build can take a long time.

---

## Français

Synora est une application Windows locale qui enrichit un catalogue Excel de produits avec des informations et des images trouvées sur le web.

### Licence

**Licence : propriétaire. Gratuit pour un usage individuel, personnel et non commercial uniquement. Toute utilisation commerciale, professionnelle, institutionnelle ou organisationnelle est strictement interdite.**

Synora **n'est pas un logiciel open-source**. La disponibilité publique du code source ne donne aucun droit de réutilisation. Le moteur de traitement reste la propriété intellectuelle de l'auteur. Les composants tiers conservent leurs licences respectives.

Consultez [LICENSE](LICENSE) pour les conditions complètes et les coordonnées de demande d'autorisation.

### Fonctionnement

1. Importer un fichier `.xlsx` ou `.xlsm`.
2. Vérifier les colonnes détectées.
3. Choisir la sélection d'images, l'enrichissement produit et le nombre de threads.
4. Cliquer sur **Exécuter**.
5. Prévisualiser le classeur enrichi ou le télécharger à l'emplacement choisi.

Le fichier original n'est jamais écrasé. Synora crée un résultat distinct dans `exports/` et stocke les images téléchargées dans un dossier associé au résultat. Les lignes déjà traitées sont réutilisées lorsque le résultat existe.

### Colonnes Excel acceptées

Synora reconnaît les noms de colonnes suivants (la casse, les accents, les espaces et la ponctuation sont ignorés) :

| Rôle | Noms de colonnes acceptés |
| --- | --- |
| Référence | `Reference`, `Ref`, `Reference produit`, `Code`, `Code produit`, `SKU`, `EAN`, `Code article`, `Article`, `No article`, `ID` |
| Désignation | `Designation`, `Description`, `Produit`, `Libelle`, `Nom`, `Nom produit`, `Titre`, `Intitule`, `Designation produit`, `Libelle produit`, `Product`, `Name`, `Title` |
| Marque | `Marque`, `Brand`, `Fabricant`, `Marque fabricant`, `Manufacturer`, `Marque produit` |
| Modèle | `Modele`, `Model`, `Modele produit`, `Reference modele`, `Ref modele`, `Model number`, `Numero de modele` |
| URL produit | `URL produit`, `URL`, `Lien`, `Lien produit`, `Page`, `Page produit`, `URL page`, `Lien fiche`, `Fiche produit`, `Product URL`, `Link`, `URL source`, `Source` |

Au moins une colonne **Désignation** ou **URL produit** doit être détectée pour que le fichier soit accepté. Les colonnes Référence, Marque, Modèle et URL sont facultatives, mais elles améliorent la correspondance des produits.

### Développement

Prérequis : Python 3.11 ou supérieur.

```bat
python -m pip install -r requirements.txt
python main.py
```

Sous Windows, le premier lancement peut demander l'autorisation réseau de Qt WebEngine.

### Tests

```bat
python -m unittest discover -s tests -v
```

Les tests synthétiques couvrent l'import Excel, la détection des colonnes, la création d'un résultat distinct et le mode hors ligne.

### Compilation Windows portable

```bat
build_windows.bat
```

Le script utilise l'environnement virtuel actif lorsqu'il est disponible. Vous pouvez sélectionner explicitement un interprète :

```bat
set PYTHON_EXE=C:\SynoraEnv\Scripts\python.exe
build_windows.bat
```

Lorsqu'aucun environnement virtuel n'est actif, le script crée et utilise un
répertoire `.venv` local. Cela évite d'installer PySide6 dans un chemin
utilisateur Windows très profond.

Une compilation réussie crée :

```text
build\dist\Synora\Synora.exe
```

Le script de compilation crée aussi un raccourci `Synora.lnk` sur le bureau
Windows. Ce raccourci utilise l'icône Synora et ouvre l'exécutable portable.

La version portable stocke les données d'exécution dans
`%LOCALAPPDATA%\Synora`. Définissez `SYNORA_DATA_DIR` pour utiliser un autre
répertoire accessible en écriture.

La distribution utilise volontairement `--onedir` : Qt WebEngine, les bibliothèques Qt et les ressources doivent rester à côté de l'exécutable. Copiez le dossier complet `build\dist\Synora` pour distribuer l'application.

Pour lancer l'application :

```bat
launch_synora_gnome.bat
```

Le lanceur démarre la distribution compilée lorsqu'elle existe. Sinon, il exécute `main.py` avec `PYTHON_EXE`, l'environnement virtuel actif ou `python`.

### Structure du projet

- `main.py` : point d'entrée de l'application Qt.
- `config.py` : chemins locaux et ressources.
- `core/extracteur_produits.py` : moteur d'extraction intégré.
- `core/engine.py` : adaptateur de traitement Qt.
- `core/excel_manager.py` : inspection, détection et sortie Excel.
- `core/image_manager.py` : téléchargement et archivage des images.
- `core/cache_manager.py` : configuration du cache JSON du moteur.
- `ui/` : fenêtre, pont QWebChannel et styles.
- `frontend_gnome/` : interface HTML/CSS/JavaScript.
- `data/` : cache d'exécution, fichiers temporaires et journaux.
- `exports/` : fichiers Excel enrichis.

### Comportement réseau

Le moteur utilise les moteurs de recherche disponibles sans clé API. Une connexion Internet est nécessaire pour rechercher les produits et les images. Si aucun moteur n'est disponible, le traitement retourne une erreur ou un résultat sans correspondance. Une image générique est explicitement marquée comme générique et n'est jamais présentée comme une correspondance exacte.

### Limites connues

- La qualité dépend des pages accessibles et des protections anti-bot des sites.
- Qt WebEngine peut nécessiter une architecture Windows 64 bits compatible avec PySide6.
- La première compilation PyInstaller peut être longue.
